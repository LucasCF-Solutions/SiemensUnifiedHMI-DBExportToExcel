import argparse
import re
import sqlite3
import sys
import threading
from contextlib import closing
from datetime import datetime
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


def alarm_select_columns(connection, table_name, database_path, selected_columns=None):
    columns_to_export = ALARM_COLUMNS if selected_columns is None else selected_columns
    table_identifier = quote_identifier(table_name)
    available_columns = {
        row[1].casefold(): row[1]
        for row in connection.execute(f"PRAGMA table_info({table_identifier})")
    }
    missing_columns = [
        source_name
        for _, source_name in columns_to_export
        if source_name.casefold() not in available_columns
    ]
    if missing_columns:
        raise ValueError(
            f"{database_path} has a LoggedAlarm table missing columns: "
            f"{', '.join(missing_columns)}"
        )

    expressions = []
    for output_name, source_name in columns_to_export:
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


def datetime_to_filetime_ticks(value):
    if value.tzinfo is not None:
        raise ValueError("Date/time filters must not include a timezone.")

    filetime_epoch = datetime(1601, 1, 1)
    elapsed = value - filetime_epoch
    return (
        (elapsed.days * 86_400 + elapsed.seconds) * FILETIME_TICKS_PER_SECOND
        + elapsed.microseconds * 10
    )


def export_alarms(
    main_database,
    output_path,
    selected_columns=None,
    start_datetime=None,
    end_datetime=None,
):
    main_database = main_database.resolve()
    child_databases = discover_alarm_databases(main_database)
    if output_path.resolve() == main_database or output_path.resolve() in child_databases:
        raise ValueError("The Excel output path must be different from every database path.")
    if selected_columns is not None and not selected_columns:
        raise ValueError("Select at least one alarm column to export.")

    start_ticks = (
        datetime_to_filetime_ticks(start_datetime)
        if start_datetime is not None
        else None
    )
    end_ticks = (
        datetime_to_filetime_ticks(end_datetime)
        if end_datetime is not None
        else None
    )
    if start_ticks is not None and end_ticks is not None and start_ticks > end_ticks:
        raise ValueError("The start date/time must be before or equal to the end date/time.")

    workbook = Workbook(write_only=True)
    used_names = set()
    sheet_number = 1
    sheet = None
    rows_in_sheet = 0
    row_count = 0
    database_count = 0
    columns_to_export = ALARM_COLUMNS if selected_columns is None else selected_columns
    output_headers = [output_name for output_name, _ in columns_to_export]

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
                connection, table_name, database_path, columns_to_export
            )
            table_identifier = quote_identifier(table_name)
            where_clauses = []
            parameters = []
            if start_ticks is not None or end_ticks is not None:
                available_columns = {
                    row[1].casefold(): row[1]
                    for row in connection.execute(
                        f"PRAGMA table_info({quote_identifier(table_name)})"
                    )
                }
                raise_time_column = available_columns.get("raisetime")
                if raise_time_column is None:
                    raise ValueError(
                        f"{database_path} has a LoggedAlarm table with no RaiseTime column."
                    )
                quoted_raise_time = quote_identifier(raise_time_column)
                if start_ticks is not None:
                    where_clauses.append(f"{quoted_raise_time} >= ?")
                    parameters.append(start_ticks)
                if end_ticks is not None:
                    where_clauses.append(f"{quoted_raise_time} <= ?")
                    parameters.append(end_ticks)
            where_clause = (
                f"WHERE {' AND '.join(where_clauses)} " if where_clauses else ""
            )
            cursor = connection.execute(
                f"SELECT {', '.join(select_columns)} FROM {table_identifier} "
                f"{where_clause}"
                "ORDER BY RaiseTime, TS, ObjectID, ElementID, SubElementID, InstanceID"
                ,
                parameters,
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


def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError as error:
        raise RuntimeError(
            "The graphical interface requires Tkinter. Run the program with a database path instead."
        ) from error

    window = tk.Tk()
    window.title("Alarm Export")
    window.minsize(580, 450)

    main_database = None
    exporting = False
    column_variables = []
    column_checkbuttons = []
    initial_directory = Path(__file__).resolve().parent.parent / "Dados" / "ALGDB"

    main_frame = tk.Frame(window, padx=16, pady=16)
    main_frame.pack(fill="both", expand=True)

    tk.Label(
        main_frame,
        text="Export alarm data",
        font=("Segoe UI", 15, "bold"),
    ).pack(anchor="w")
    tk.Label(
        main_frame,
        text="Select a main database and choose the alarm columns to include.",
    ).pack(anchor="w", pady=(4, 12))

    database_label = tk.Label(
        main_frame,
        text="No main database selected",
        anchor="w",
        justify="left",
        wraplength=540,
    )
    database_label.pack(fill="x", pady=(0, 10))

    controls = tk.Frame(main_frame)
    controls.pack(fill="x", pady=(0, 12))

    def select_main_database():
        nonlocal main_database
        selected_path = filedialog.askopenfilename(
            parent=window,
            title="Select the main alarm logging database",
            initialdir=str(initial_directory) if initial_directory.is_dir() else None,
            filetypes=[
                ("Alarm logging main databases", "*AlarmLoggingDatabase.db3"),
                ("SQLite databases", "*.db *.db3 *.sqlite *.sqlite3"),
                ("All files", "*.*"),
            ],
        )
        if not selected_path:
            return

        main_database = Path(selected_path)
        database_label.configure(text=str(main_database))
        status_label.configure(text="Choose the columns to export.")

    choose_button = tk.Button(
        controls,
        text="Select main database...",
        command=select_main_database,
    )
    choose_button.pack(side="left")

    columns_frame = tk.LabelFrame(
        main_frame,
        text="Alarm columns to export",
        padx=10,
        pady=8,
    )
    columns_frame.pack(fill="both", expand=True)

    date_range_frame = tk.LabelFrame(
        main_frame,
        text="Optional RaiseTime range (UTC)",
        padx=10,
        pady=8,
    )
    date_range_frame.pack(fill="x", pady=(0, 10))
    tk.Label(
        date_range_frame,
        text="Format: YYYY-MM-DD HH:MM:SS. Leave either field blank for no limit.",
    ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 6))
    tk.Label(date_range_frame, text="Start:").grid(row=1, column=0, sticky="w")
    start_entry = tk.Entry(date_range_frame, width=22)
    start_entry.grid(row=1, column=1, sticky="w", padx=(4, 16))
    tk.Label(date_range_frame, text="End:").grid(row=1, column=2, sticky="w")
    end_entry = tk.Entry(date_range_frame, width=22)
    end_entry.grid(row=1, column=3, sticky="w", padx=(4, 0))

    for index, (output_name, _) in enumerate(ALARM_COLUMNS):
        variable = tk.BooleanVar(value=True)
        column_variables.append(variable)
        checkbutton = tk.Checkbutton(
            columns_frame,
            text=output_name,
            variable=variable,
            anchor="w",
        )
        checkbutton.grid(row=index % 8, column=index // 8, sticky="w", padx=(0, 24))
        column_checkbuttons.append(checkbutton)

    selection_buttons = tk.Frame(main_frame)
    selection_buttons.pack(fill="x", pady=(8, 0))

    def select_all_columns():
        for variable in column_variables:
            variable.set(True)

    def clear_columns():
        for variable in column_variables:
            variable.set(False)

    select_all_button = tk.Button(
        selection_buttons,
        text="Select all",
        command=select_all_columns,
    )
    select_all_button.pack(side="left")
    clear_button = tk.Button(
        selection_buttons,
        text="Clear selection",
        command=clear_columns,
    )
    clear_button.pack(side="left", padx=(8, 0))

    status_label = tk.Label(main_frame, text="Choose a main database to begin.", anchor="w")
    status_label.pack(fill="x", pady=(10, 0))

    def parse_datetime_entry(entry, label):
        value = entry.get().strip()
        if not value:
            return None
        try:
            return datetime.strptime(value, "%Y-%m-%d %H:%M:%S")
        except ValueError as error:
            raise ValueError(
                f"{label} must use YYYY-MM-DD HH:MM:SS (for example, "
                "2026-03-15 14:30:00)."
            ) from error

    def finish_export(result, error, output_path):
        nonlocal exporting
        exporting = False
        choose_button.configure(state="normal")
        select_all_button.configure(state="normal")
        clear_button.configure(state="normal")
        export_button.configure(state="normal", text="Export")
        for variable in column_checkbuttons:
            variable.configure(state="normal")
        start_entry.configure(state="normal")
        end_entry.configure(state="normal")

        if error is not None:
            status_label.configure(text="Export failed.")
            messagebox.showerror("Export failed", str(error), parent=window)
            return

        database_count, row_count, sheet_count = result
        status_label.configure(text=f"Export complete: {row_count:,} row(s).")
        messagebox.showinfo(
            "Export complete",
            f"Exported {row_count:,} alarm row(s) from {database_count} child "
            f"database(s) into {sheet_count} worksheet(s).\n\nSaved to:\n{output_path}",
            parent=window,
        )

    def export_selected():
        nonlocal exporting
        if main_database is None:
            messagebox.showwarning(
                "Select a database",
                "Choose the main database before exporting.",
                parent=window,
            )
            return

        selected_columns = tuple(
            column
            for column, variable in zip(ALARM_COLUMNS, column_variables)
            if variable.get()
        )
        if not selected_columns:
            messagebox.showwarning(
                "Select columns",
                "Select at least one alarm column to export.",
                parent=window,
            )
            return

        try:
            start_datetime = parse_datetime_entry(start_entry, "Start date/time")
            end_datetime = parse_datetime_entry(end_entry, "End date/time")
        except ValueError as error:
            messagebox.showerror("Invalid date/time", str(error), parent=window)
            return
        if (
            start_datetime is not None
            and end_datetime is not None
            and start_datetime > end_datetime
        ):
            messagebox.showerror(
                "Invalid date/time range",
                "The start date/time must be before or equal to the end date/time.",
                parent=window,
            )
            return

        output_path = filedialog.asksaveasfilename(
            parent=window,
            title="Save exported alarm data",
            initialdir=str(main_database.parent),
            initialfile=f"{main_database.stem}_ExportAlarms.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output_path:
            return

        exporting = True
        choose_button.configure(state="disabled")
        select_all_button.configure(state="disabled")
        clear_button.configure(state="disabled")
        export_button.configure(state="disabled", text="Exporting...")
        for variable in column_checkbuttons:
            variable.configure(state="disabled")
        start_entry.configure(state="disabled")
        end_entry.configure(state="disabled")
        status_label.configure(text="Exporting alarm data. Please wait...")

        def export_in_background():
            try:
                result = export_alarms(
                    main_database,
                    Path(output_path),
                    selected_columns,
                    start_datetime,
                    end_datetime,
                )
            except (OSError, sqlite3.Error, RuntimeError, ValueError) as error:
                window.after(0, finish_export, None, error, output_path)
            else:
                window.after(0, finish_export, result, None, output_path)

        threading.Thread(target=export_in_background, daemon=True).start()

    export_button = tk.Button(
        controls,
        text="Export",
        command=export_selected,
    )
    export_button.pack(side="right")

    def close_window():
        if exporting:
            messagebox.showwarning(
                "Export in progress",
                "Please wait for the export to finish before closing.",
                parent=window,
            )
            return
        window.destroy()

    window.protocol("WM_DELETE_WINDOW", close_window)
    window.mainloop()


def main():
    parser = argparse.ArgumentParser(
        description=(
            "Launch the column-selection interface when no database is provided, "
            "or export LoggedAlarm fields from all child databases referenced by "
            "the main database's iseg_table."
        )
    )
    parser.add_argument(
        "database",
        nargs="?",
        type=Path,
        help="Path to the main alarm logging database (launches the interface when omitted)",
    )
    parser.add_argument(
        "output",
        nargs="?",
        type=Path,
        help="Excel output path (defaults to <database>_ExportAlarms.xlsx)",
    )
    args = parser.parse_args()

    if args.database is None and args.output is None:
        try:
            run_gui()
        except RuntimeError as error:
            parser.exit(1, f"Error: {error}\n")
        return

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
