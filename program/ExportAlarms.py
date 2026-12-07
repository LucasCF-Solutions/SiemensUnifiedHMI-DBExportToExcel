import argparse
import re
import sqlite3
import sys
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell


EXCEL_MAX_ROWS = 1_048_576
MAX_DATA_ROWS_PER_SHEET = min(1_000_000, EXCEL_MAX_ROWS - 1)
FETCH_SIZE = 1_000
DATABASE_EXTENSIONS = {".db", ".db3", ".sqlite", ".sqlite3"}
FILETIME_TICKS_PER_SECOND = 10_000_000
FILETIME_UNIX_EPOCH_OFFSET_SECONDS = 11_644_473_600

ALARM_COLUMNS = (
    ("ID", "ID"),
    ("Name", "Name"),
    ("Class", "Class"),
    ("Area", "Area"),
    ("State", "State"),
    ("State Text", "StateText"),
    ("Quality", "Quality"),
    ("EventText", "EventText"),
    ("AlarmText1", "AlarmText1"),
    ("AlarmText2", "AlarmText2"),
    ("AlarmText3", "AlarmText3"),
    ("AlarmText4", "AlarmText4"),
    ("AlarmText5", "AlarmText5"),
    ("RaiseTime", "RaiseTime"),
    ("AcknowledgmentTime", "AcknowledgmentTime"),
    ("ClearTime", "ClearTime"),
)
DATETIME_COLUMNS = {"raisetime", "acknowledgmenttime", "cleartime"}


def quote_identifier(identifier):
    return '"' + identifier.replace('"', '""') + '"'


def unique_sheet_name(name, used_names):
    base_name = re.sub(r"[\[\]:*?/\\]", "_", name).strip("'") or "Sheet"
    base_name = base_name[:31]
    candidate = base_name
    suffix_number = 2

    while candidate.casefold() in used_names:
        suffix = f"_{suffix_number}"
        candidate = f"{base_name[:31 - len(suffix)]}{suffix}"
        suffix_number += 1

    used_names.add(candidate.casefold())
    return candidate


def excel_value(sheet, value):
    if isinstance(value, bytes):
        value = value.hex()
    if isinstance(value, str) and len(value) > 32_767:
        raise ValueError("A database value exceeds Excel's 32,767-character cell limit.")
    cell = WriteOnlyCell(sheet, value=value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def find_table(connection, table_name):
    return connection.execute(
        "SELECT name FROM sqlite_master "
        "WHERE type = 'table' AND name = ? COLLATE NOCASE",
        (table_name,),
    ).fetchone()


def discover_alarm_databases(main_database):
    main_uri = main_database.resolve().as_uri() + "?mode=ro"
    with closing(sqlite3.connect(main_uri, uri=True)) as connection:
        table_row = find_table(connection, "iseg_table")
        storage_row = find_table(connection, "iseg_storage")
        if table_row is None or storage_row is None:
            raise ValueError(
                "The main database must contain iseg_table and iseg_storage."
            )

        table_name = table_row[0]
        storage_name = storage_row[0]
        table_columns = {
            row[1].casefold(): row[1]
            for row in connection.execute(
                f"PRAGMA table_info({quote_identifier(table_name)})"
            )
        }
        storage_columns = {
            row[1].casefold(): row[1]
            for row in connection.execute(
                f"PRAGMA table_info({quote_identifier(storage_name)})"
            )
        }
        required_table_columns = {"suffix", "fk_storageid"}
        required_storage_columns = {"pk_storageid", "folder"}
        if not required_table_columns.issubset(table_columns):
            raise ValueError(
                "iseg_table must contain Suffix and fk_StorageId columns."
            )
        if not required_storage_columns.issubset(storage_columns):
            raise ValueError(
                "iseg_storage must contain pk_StorageId and Folder columns."
            )

        suffix_column = quote_identifier(table_columns["suffix"])
        foreign_key_column = quote_identifier(table_columns["fk_storageid"])
        storage_id_column = quote_identifier(storage_columns["pk_storageid"])
        folder_column = quote_identifier(storage_columns["folder"])
        folder_rows = connection.execute(
            f"SELECT DISTINCT s.{folder_column} "
            f"FROM {quote_identifier(table_name)} AS t "
            f"JOIN {quote_identifier(storage_name)} AS s "
            f"ON s.{storage_id_column} = t.{foreign_key_column} "
            f"WHERE t.{suffix_column} = ? COLLATE NOCASE "
            f"AND s.{folder_column} IS NOT NULL "
            f"AND TRIM(s.{folder_column}) != ''",
            ("LoggedAlarm",),
        ).fetchall()

    if not folder_rows:
        raise ValueError("iseg_table has no LoggedAlarm entry linked to iseg_storage.")

    databases = []
    seen_databases = set()
    for (folder_value,) in folder_rows:
        folder_path = Path(folder_value)
        if not folder_path.is_absolute():
            folder_path = main_database.parent / folder_path
        folder_path = folder_path.resolve()

        if folder_path.is_file():
            candidates = (
                [folder_path]
                if folder_path.suffix.casefold() in DATABASE_EXTENSIONS
                else []
            )
        elif folder_path.is_dir():
            candidates = sorted(
                (
                    path
                    for path in folder_path.iterdir()
                    if path.is_file()
                    and path.suffix.casefold() in DATABASE_EXTENSIONS
                ),
                key=lambda path: path.name.casefold(),
            )
        else:
            candidates = []

        if not candidates:
            raise FileNotFoundError(
                f"No child SQLite databases found in mapped folder: {folder_path}"
            )

        for candidate in candidates:
            candidate = candidate.resolve()
            if candidate not in seen_databases:
                seen_databases.add(candidate)
                databases.append(candidate)

    return sorted(databases, key=lambda path: (str(path.parent).casefold(), path.name.casefold()))


def alarm_select_columns(connection, table_name, database_path):
    table_identifier = quote_identifier(table_name)
    available_columns = {
        row[1].casefold(): row[1]
        for row in connection.execute(f"PRAGMA table_info({table_identifier})")
    }
    missing_columns = [
        source_name
        for _, source_name in ALARM_COLUMNS
        if source_name.casefold() not in available_columns
    ]
    if missing_columns:
        raise ValueError(
            f"{database_path} has a LoggedAlarm table missing columns: "
            f"{', '.join(missing_columns)}"
        )

    expressions = []
    for output_name, source_name in ALARM_COLUMNS:
        source_column = quote_identifier(available_columns[source_name.casefold()])
        output_column = quote_identifier(output_name)
        if source_name.casefold() in DATETIME_COLUMNS:
            expressions.append(
                f"datetime(({source_column} / {FILETIME_TICKS_PER_SECOND}) - "
                f"{FILETIME_UNIX_EPOCH_OFFSET_SECONDS}, 'unixepoch') "
                f"AS {output_column}"
            )
        else:
            expressions.append(f"{source_column} AS {output_column}")

    return expressions


def export_alarms(main_database, output_path):
    main_database = main_database.resolve()
    child_databases = discover_alarm_databases(main_database)
    if output_path.resolve() == main_database or output_path.resolve() in child_databases:
        raise ValueError("The Excel output path must be different from every database path.")

    workbook = Workbook(write_only=True)
    used_names = set()
    sheet_number = 1
    sheet = None
    rows_in_sheet = 0
    row_count = 0
    database_count = 0
    output_headers = [output_name for output_name, _ in ALARM_COLUMNS]

    for database_path in child_databases:
        database_uri = database_path.as_uri() + "?mode=ro"
        with closing(sqlite3.connect(database_uri, uri=True)) as connection:
            table_row = find_table(connection, "LoggedAlarm")
            if table_row is None:
                raise ValueError(
                    f"{database_path} is referenced for LoggedAlarm but has no "
                    "LoggedAlarm table."
                )

            table_name = table_row[0]
            select_columns = alarm_select_columns(
                connection, table_name, database_path
            )
            table_identifier = quote_identifier(table_name)
            cursor = connection.execute(
                f"SELECT {', '.join(select_columns)} FROM {table_identifier} "
                "ORDER BY RaiseTime, TS, ObjectID, ElementID, SubElementID, InstanceID"
            )

            if sheet is None:
                sheet = workbook.create_sheet(
                    unique_sheet_name("LoggedAlarm", used_names)
                )
                sheet.append([excel_value(sheet, header) for header in output_headers])

            while True:
                rows = cursor.fetchmany(FETCH_SIZE)
                if not rows:
                    break

                for row in rows:
                    if rows_in_sheet >= MAX_DATA_ROWS_PER_SHEET:
                        sheet_number += 1
                        sheet = workbook.create_sheet(
                            unique_sheet_name(f"LoggedAlarm_{sheet_number}", used_names)
                        )
                        sheet.append(
                            [excel_value(sheet, header) for header in output_headers]
                        )
                        rows_in_sheet = 0

                    sheet.append([excel_value(sheet, value) for value in row])
                    rows_in_sheet += 1
                    row_count += 1

            database_count += 1

    if sheet is None:
        raise ValueError("No child LoggedAlarm databases were exported.")

    workbook.save(output_path)
    return database_count, row_count, sheet_number


def choose_main_database():
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError as error:
        raise RuntimeError(
            "The file picker requires Tkinter. Run the program with a database path instead."
        ) from error

    initial_directory = Path(__file__).resolve().parent.parent / "Dados" / "ALGDB"
    window = tk.Tk()
    window.withdraw()
    try:
        selected_path = filedialog.askopenfilename(
            title="Select the main alarm logging database",
            initialdir=str(initial_directory) if initial_directory.is_dir() else None,
            filetypes=[
                ("Alarm logging main databases", "*AlarmLoggingDatabase.db3"),
                ("SQLite databases", "*.db *.db3 *.sqlite *.sqlite3"),
                ("All files", "*.*"),
            ],
        )
    finally:
        window.destroy()

    return Path(selected_path) if selected_path else None


def main():
    parser = argparse.ArgumentParser(
        description=(
            "Export selected LoggedAlarm fields from all child databases referenced "
            "by the main database's iseg_table."
        )
    )
    parser.add_argument(
        "database",
        nargs="?",
        type=Path,
        help="Path to the main alarm logging database (opens a file picker if omitted)",
    )
    parser.add_argument(
        "output",
        nargs="?",
        type=Path,
        help="Excel output path (defaults to <database>_ExportAlarms.xlsx)",
    )
    args = parser.parse_args()

    main_database = args.database or choose_main_database()
    if main_database is None:
        print("No database selected.")
        return
    if not main_database.is_file():
        parser.error(f"Main database file not found: {main_database}")

    output_path = args.output or main_database.with_name(
        f"{main_database.stem}_ExportAlarms.xlsx"
    )
    try:
        database_count, row_count, sheet_count = export_alarms(
            main_database, output_path
        )
    except (OSError, sqlite3.Error, RuntimeError, ValueError) as error:
        parser.exit(1, f"Error: {error}\n")

    print(
        f"Exported {row_count} alarm row(s) from {database_count} child database(s) "
        f"into {sheet_count} worksheet(s): {output_path}"
    )


if __name__ == "__main__":
    main()
