import argparse
import re
import sqlite3
import sys
from collections import deque
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell


EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
MAX_DATA_ROWS_PER_SHEET = min(1_000_000, EXCEL_MAX_ROWS - 1)
FETCH_SIZE = 1_000
DATABASE_EXTENSIONS = {".db", ".db3", ".sqlite", ".sqlite3"}
FILETIME_TICKS_PER_SECOND = 10_000_000
FILETIME_UNIX_EPOCH_OFFSET_SECONDS = 11_644_473_600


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


def referenced_databases(database_path):
    database_uri = database_path.resolve().as_uri() + "?mode=ro"
    with closing(sqlite3.connect(database_uri, uri=True)) as connection:
        storage_table = connection.execute(
            "SELECT name FROM sqlite_master "
            "WHERE type = 'table' AND name = 'iseg_storage'"
        ).fetchone()
        if storage_table is None:
            return []

        columns = {
            row[1].casefold()
            for row in connection.execute("PRAGMA table_info(iseg_storage)")
        }
        if "folder" not in columns:
            return []

        folders = connection.execute(
            "SELECT DISTINCT Folder FROM iseg_storage "
            "WHERE Folder IS NOT NULL AND TRIM(Folder) != ''"
        ).fetchall()

    databases = []
    warned_folders = set()
    for (folder_value,) in folders:
        folder_path = Path(folder_value)
        if not folder_path.is_absolute():
            folder_path = database_path.parent / folder_path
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
                    if path.is_file() and path.suffix.casefold() in DATABASE_EXTENSIONS
                ),
                key=lambda path: path.name.casefold(),
            )
        else:
            candidates = []

        if not candidates and folder_path not in warned_folders:
            print(
                f"Warning: no SQLite databases found in referenced folder: {folder_path}",
                file=sys.stderr,
            )
            warned_folders.add(folder_path)

        databases.extend(candidates)

    return databases


def discover_databases(database_path):
    root_database = database_path.resolve()
    databases = []
    pending = deque([root_database])
    discovered = {root_database}

    while pending:
        current_database = pending.popleft()
        databases.append(current_database)
        for child_database in referenced_databases(current_database):
            child_database = child_database.resolve()
            if child_database not in discovered:
                discovered.add(child_database)
                pending.append(child_database)

    return databases


def group_databases_by_folder(databases):
    groups = {}
    for database_path in databases:
        groups.setdefault(database_path.parent, []).append(database_path)

    return sorted(
        (
            (
                folder_path,
                sorted(paths, key=lambda path: path.name.casefold()),
            )
            for folder_path, paths in groups.items()
        ),
        key=lambda group: str(group[0]).casefold(),
    )


def load_logging_tag_names(database_path):
    database_uri = database_path.resolve().as_uri() + "?mode=ro"
    with closing(sqlite3.connect(database_uri, uri=True)) as connection:
        table_row = connection.execute(
            "SELECT name FROM sqlite_master "
            "WHERE type = 'table' AND name = ? COLLATE NOCASE",
            ("loggingTag",),
        ).fetchone()
        if table_row is None:
            raise ValueError(
                "The selected main database must contain the LoggingTag table."
            )

        table_name = table_row[0]
        columns = {
            row[1].casefold(): row[1]
            for row in connection.execute(
                f"PRAGMA table_info({quote_identifier(table_name)})"
            )
        }
        if "pk_key" not in columns or "name" not in columns:
            raise ValueError(
                "The main LoggingTag table must contain pk_Key and Name columns."
            )

        key_column = quote_identifier(columns["pk_key"])
        name_column = quote_identifier(columns["name"])
        rows = connection.execute(
            f"SELECT {key_column}, {name_column} "
            f"FROM {quote_identifier(table_name)}"
        ).fetchall()
        return dict(rows)


def get_variable_sheet(
    variable_id,
    variable_name,
    output_headers,
    workbook,
    used_names,
    sheets_by_id,
    sections,
):
    sheet_state = sheets_by_id.get(variable_id)
    if sheet_state is None:
        sheet_name = str(variable_id) if variable_id is not None else "Unknown"
        sheet_title = unique_sheet_name(sheet_name, used_names)
        sheet = workbook.create_sheet(sheet_title)
        sheet.append([excel_value(sheet, header) for header in output_headers])
        section = {
            "pk_fk_id": variable_id,
            "name": variable_name,
            "sheet_name": sheet_title,
            "section_number": 1,
            "row_count": 0,
        }
        sections.append(section)
        sheet_state = {
            "sheet": sheet,
            "sheet_title": sheet_title,
            "section_number": 1,
            "row_count": 0,
            "headers": tuple(output_headers),
            "name": variable_name,
            "section": section,
        }
        sheets_by_id[variable_id] = sheet_state
    else:
        if sheet_state["headers"] != tuple(output_headers):
            raise ValueError(
                f"Table schemas differ for variable {variable_name!r}; "
                "cannot combine its rows."
            )
        if sheet_state["name"] != variable_name:
            raise ValueError(
                f"pk_fk_Id {variable_id!r} maps to different LoggingTag.Name values."
            )

    return sheet_state


def create_next_id_sheet(
    sheet_state,
    variable_id,
    variable_name,
    output_headers,
    workbook,
    used_names,
    sections,
):
    sheet_state["section_number"] += 1
    suffix = f"_{sheet_state['section_number']}"
    requested_title = (
        f"{sheet_state['sheet_title'][:31 - len(suffix)]}{suffix}"
    )
    sheet_title = unique_sheet_name(requested_title, used_names)
    sheet = workbook.create_sheet(sheet_title)
    sheet.append([excel_value(sheet, header) for header in output_headers])
    section = {
        "pk_fk_id": variable_id,
        "name": variable_name,
        "sheet_name": sheet_title,
        "section_number": sheet_state["section_number"],
        "row_count": 0,
    }
    sections.append(section)
    sheet_state["sheet"] = sheet
    sheet_state["section"] = section
    sheet_state["row_count"] = 0


def export_logged_process_values(
    folder_path,
    database_paths,
    workbook,
    used_names,
    tag_names,
    sheets_by_id,
    sections,
):
    data_row_count = 0
    unmatched_count = 0
    exported_database_count = 0
    source_headers = None
    output_headers = None
    foreign_key_index = None

    for database_path in database_paths:
        database_uri = database_path.as_uri() + "?mode=ro"
        with closing(sqlite3.connect(database_uri, uri=True)) as connection:
            table = connection.execute(
                "SELECT name FROM sqlite_master "
                "WHERE type = 'table' AND name = ? COLLATE NOCASE",
                ("LoggedProcessValue",),
            ).fetchone()
            if table is None:
                continue

            table_name = table[0]
            quoted_table_name = quote_identifier(table_name)
            headers = [
                row[1]
                for row in connection.execute(
                    f"PRAGMA table_info({quoted_table_name})"
                )
            ]
            if len(headers) + 1 > EXCEL_MAX_COLUMNS:
                raise ValueError(
                    f"Table {table_name!r} in {database_path} has too many columns."
                )

            timestamp_column = next(
                (header for header in headers if header.casefold() == "pk_timestamp"),
                None,
            )
            if timestamp_column is None:
                raise ValueError(
                    f"Table {table_name!r} in {database_path} has no pk_TimeStamp column."
                )

            foreign_key_index = next(
                (
                    index
                    for index, header in enumerate(headers)
                    if header.casefold() == "pk_fk_id"
                ),
                None,
            )
            if foreign_key_index is None:
                raise ValueError(
                    f"Table {table_name!r} in {database_path} has no pk_fk_Id column."
                )

            if source_headers is None:
                source_headers = headers
                output_headers = list(headers)
                output_headers.insert(foreign_key_index + 1, "Name")
            elif headers != source_headers:
                raise ValueError(
                    f"Table schemas differ within folder {folder_path}; "
                    f"cannot combine {database_path}."
                )

            select_columns = []
            for header in headers:
                quoted_column = quote_identifier(header)
                if header.casefold() == "pk_timestamp":
                    select_columns.append(
                        f"datetime(({quoted_column} / {FILETIME_TICKS_PER_SECOND}) - "
                        f"{FILETIME_UNIX_EPOCH_OFFSET_SECONDS}, 'unixepoch') "
                        f"AS {quoted_column}"
                    )
                else:
                    select_columns.append(quoted_column)
            timestamp_order = quote_identifier(timestamp_column)
            foreign_key_order = quote_identifier(headers[foreign_key_index])
            cursor = connection.execute(
                f"SELECT {', '.join(select_columns)} FROM {quoted_table_name} "
                f"ORDER BY {timestamp_order}, {foreign_key_order}"
            )

            while True:
                rows = cursor.fetchmany(FETCH_SIZE)
                if not rows:
                    break

                for row in rows:
                    row_values = list(row)
                    foreign_key_value = row_values[foreign_key_index]
                    name_value = tag_names.get(foreign_key_value)
                    if foreign_key_value not in tag_names:
                        unmatched_count += 1

                    variable_sheet = get_variable_sheet(
                        foreign_key_value,
                        name_value,
                        output_headers,
                        workbook,
                        used_names,
                        sheets_by_id,
                        sections,
                    )
                    if variable_sheet["row_count"] >= MAX_DATA_ROWS_PER_SHEET:
                        create_next_id_sheet(
                            variable_sheet,
                            foreign_key_value,
                            name_value,
                            output_headers,
                            workbook,
                            used_names,
                            sections,
                        )

                    row_values.insert(foreign_key_index + 1, name_value)
                    variable_sheet["sheet"].append(
                        [excel_value(variable_sheet["sheet"], value) for value in row_values]
                    )
                    variable_sheet["row_count"] += 1
                    variable_sheet["section"]["row_count"] += 1
                    data_row_count += 1

            exported_database_count += 1

    return exported_database_count, data_row_count, unmatched_count


def export_database(database_path, output_path):
    root_database = database_path.resolve()
    databases = discover_databases(root_database)
    if output_path.resolve() in databases:
        raise ValueError("The Excel output path must be different from every database path.")

    tag_names = load_logging_tag_names(root_database)
    workbook = Workbook(write_only=True)
    used_names = set()
    index_sheet = workbook.create_sheet(unique_sheet_name("Index", used_names))
    index_sheet.append(["pk_fk_Id", "Name", "Worksheet", "Rows"])
    sheets_by_id = {}
    sections = []
    folder_count = 0
    database_count = 0
    row_count = 0
    unmatched_count = 0

    for folder_path, folder_databases in group_databases_by_folder(databases):
        exported_databases, exported_rows, unmatched_rows = export_logged_process_values(
            folder_path,
            folder_databases,
            workbook,
            used_names,
            tag_names,
            sheets_by_id,
            sections,
        )
        if exported_databases:
            folder_count += 1
            database_count += exported_databases
            row_count += exported_rows
            unmatched_count += unmatched_rows

    if not sections:
        index_sheet.append(["", "", "No LoggedProcessValue rows found", 0])
    else:
        for section in sections:
            index_sheet.append(
                [
                    section["pk_fk_id"],
                    section["name"],
                    section["sheet_name"],
                    section["row_count"],
                ]
            )
    workbook.save(output_path)
    return (
        folder_count,
        database_count,
        row_count,
        unmatched_count,
        len(sections),
    )


def choose_database():
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError as error:
        raise RuntimeError(
            "The file picker requires Tkinter. Run the program with a database path instead."
        ) from error

    window = tk.Tk()
    window.withdraw()
    try:
        selected_path = filedialog.askopenfilename(
            title="Select the main tag logging database",
            filetypes=[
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
            "Export LoggedProcessValue rows from a main tag logging database and "
            "its referenced archives, with an index and sheets named by pk_fk_Id. "
            "Sheets split after 1,000,000 data rows."
        )
    )
    parser.add_argument(
        "database",
        nargs="?",
        type=Path,
        help="Path to the main tag logging database (opens a file picker when omitted)",
    )
    parser.add_argument(
        "output",
        nargs="?",
        type=Path,
        help="Excel output path (defaults to the database name with .xlsx)",
    )
    args = parser.parse_args()

    database_path = args.database or choose_database()
    if database_path is None:
        print("No database selected.")
        return
    if not database_path.is_file():
        parser.error(f"Database file not found: {database_path}")

    output_path = args.output or database_path.with_suffix(".xlsx")
    try:
        (
            folder_count,
            database_count,
            row_count,
            unmatched_count,
            sheet_count,
        ) = export_database(database_path, output_path)
    except (OSError, sqlite3.Error, RuntimeError, ValueError) as error:
        parser.exit(1, f"Error: {error}\n")

    print(
        f"Exported {row_count} LoggedProcessValue row(s) from {database_count} "
        f"database(s) in {folder_count} subfolder(s), across {sheet_count} "
        f"data worksheet(s), to {output_path}"
    )
    if unmatched_count:
        print(
            f"Warning: {unmatched_count} row(s) had pk_fk_Id values with no "
            "matching LoggingTag.Name via pk_Key.",
            file=sys.stderr,
        )


if __name__ == "__main__":
    main()
