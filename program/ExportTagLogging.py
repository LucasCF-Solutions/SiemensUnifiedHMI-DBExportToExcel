import argparse
import re
import sqlite3
import sys
import threading
from collections import deque
from contextlib import closing
from datetime import datetime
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


def datetime_to_filetime_ticks(value):
    if value.tzinfo is not None:
        raise ValueError("Date/time filters must not include a timezone.")

    elapsed = value - datetime(1601, 1, 1)
    return (
        (elapsed.days * 86_400 + elapsed.seconds) * FILETIME_TICKS_PER_SECOND
        + elapsed.microseconds * 10
    )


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
    selected_tag_ids=None,
    start_timestamp=None,
    end_timestamp_exclusive=None,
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
            where_clauses = []
            query_parameters = []
            if selected_tag_ids is not None:
                connection.execute(
                    "CREATE TEMP TABLE selected_tag_ids (id PRIMARY KEY)"
                )
                connection.executemany(
                    "INSERT INTO selected_tag_ids (id) VALUES (?)",
                    ((tag_id,) for tag_id in selected_tag_ids),
                )
                where_clauses.append(
                    "EXISTS ("
                    "SELECT 1 FROM selected_tag_ids "
                    f"WHERE selected_tag_ids.id = {foreign_key_order})"
                )
            if start_timestamp is not None:
                where_clauses.append(f"{timestamp_order} >= ?")
                query_parameters.append(start_timestamp)
            if end_timestamp_exclusive is not None:
                where_clauses.append(f"{timestamp_order} < ?")
                query_parameters.append(end_timestamp_exclusive)
            where_clause = f" WHERE {' AND '.join(where_clauses)}" if where_clauses else ""
            query = (
                f"SELECT {', '.join(select_columns)} FROM {quoted_table_name}"
                f"{where_clause} ORDER BY {timestamp_order}, {foreign_key_order}"
            )
            cursor = connection.execute(query, query_parameters)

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


def export_database(
    database_path,
    output_path,
    selected_tag_ids=None,
    start_datetime=None,
    end_datetime=None,
):
    if (
        start_datetime is not None
        and end_datetime is not None
        and start_datetime > end_datetime
    ):
        raise ValueError("The start date/time must be before or equal to the end date/time.")

    start_timestamp = (
        datetime_to_filetime_ticks(start_datetime)
        if start_datetime is not None
        else None
    )
    end_timestamp_exclusive = (
        datetime_to_filetime_ticks(end_datetime)
        + (
            FILETIME_TICKS_PER_SECOND
            if end_datetime.microsecond == 0
            else 10
        )
        if end_datetime is not None
        else None
    )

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
            selected_tag_ids,
            start_timestamp,
            end_timestamp_exclusive,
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


def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError as error:
        raise RuntimeError(
            "The graphical interface requires Tkinter. Run the program with a database path instead."
        ) from error

    window = tk.Tk()
    window.title("Tag Logging Export")
    window.minsize(620, 560)

    database_path = None
    tag_options = []
    exporting = False

    main_frame = tk.Frame(window, padx=16, pady=16)
    main_frame.pack(fill="both", expand=True)

    tk.Label(
        main_frame,
        text="Export tag logging data",
        font=("Segoe UI", 15, "bold"),
    ).pack(anchor="w")
    tk.Label(
        main_frame,
        text="Select a main database, choose the variables to export, then click Export.",
    ).pack(anchor="w", pady=(4, 12))

    database_label = tk.Label(
        main_frame,
        text="No main database selected",
        anchor="w",
        justify="left",
        wraplength=570,
    )
    database_label.pack(fill="x", pady=(0, 8))

    controls = tk.Frame(main_frame)
    controls.pack(fill="x", pady=(0, 12))

    variable_frame = tk.Frame(main_frame)
    variable_frame.pack(fill="both", expand=True)
    tk.Label(
        variable_frame,
        text="Variables from LoggingTag (select one or more):",
    ).pack(anchor="w", pady=(0, 5))

    list_frame = tk.Frame(variable_frame)
    list_frame.pack(fill="both", expand=True)
    variable_list = tk.Listbox(
        list_frame,
        selectmode=tk.EXTENDED,
        exportselection=False,
        height=16,
    )
    scrollbar = tk.Scrollbar(list_frame, orient="vertical", command=variable_list.yview)
    variable_list.configure(yscrollcommand=scrollbar.set)
    variable_list.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    date_range_frame = tk.LabelFrame(
        main_frame,
        text="Optional pk_TimeStamp range (UTC)",
        padx=10,
        pady=8,
    )
    date_range_frame.pack(fill="x", pady=(10, 0))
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

    def select_main_database():
        nonlocal database_path, tag_options
        selected_path = filedialog.askopenfilename(
            parent=window,
            title="Select the main tag logging database",
            filetypes=[
                ("SQLite databases", "*.db *.db3 *.sqlite *.sqlite3"),
                ("All files", "*.*"),
            ],
        )
        if not selected_path:
            return

        selected_database = Path(selected_path)
        try:
            tag_names = load_logging_tag_names(selected_database)
        except (OSError, sqlite3.Error, ValueError) as error:
            messagebox.showerror("Could not load variables", str(error), parent=window)
            return

        if not tag_names:
            messagebox.showerror(
                "No variables found",
                "The selected database's LoggingTag table contains no variables.",
                parent=window,
            )
            return

        database_path = selected_database
        tag_options = sorted(
            tag_names.items(),
            key=lambda item: (
                str(item[1] or "").casefold(),
                str(item[0]).casefold(),
            ),
        )
        variable_list.delete(0, tk.END)
        for variable_id, variable_name in tag_options:
            display_name = str(variable_name) if variable_name not in (None, "") else "(unnamed)"
            variable_list.insert(tk.END, f"{display_name}  (ID: {variable_id})")

        database_label.configure(text=str(database_path))
        status_label.configure(
            text=f"{len(tag_options)} variable(s) loaded. Select the ones to export."
        )

    def select_all():
        variable_list.select_set(0, tk.END)

    def clear_selection():
        variable_list.selection_clear(0, tk.END)

    def finish_export(result, error, output_path):
        nonlocal exporting
        exporting = False
        choose_button.configure(state="normal")
        select_all_button.configure(state="normal")
        clear_button.configure(state="normal")
        export_button.configure(state="normal", text="Export")
        variable_list.configure(state="normal")
        start_entry.configure(state="normal")
        end_entry.configure(state="normal")

        if error is not None:
            status_label.configure(text="Export failed.")
            messagebox.showerror("Export failed", str(error), parent=window)
            return

        folder_count, database_count, row_count, unmatched_count, sheet_count = result
        status_label.configure(text=f"Export complete: {row_count:,} row(s).")
        message = (
            f"Exported {row_count:,} row(s) from {database_count} database(s) "
            f"in {folder_count} subfolder(s), across {sheet_count} worksheet(s).\n\n"
            f"Saved to:\n{output_path}"
        )
        if unmatched_count:
            message += (
                f"\n\n{unmatched_count:,} row(s) had IDs with no matching "
                "LoggingTag variable."
            )
        messagebox.showinfo("Export complete", message, parent=window)

    def export_selected():
        nonlocal exporting
        if database_path is None:
            messagebox.showwarning(
                "Select a database",
                "Choose the main database before exporting.",
                parent=window,
            )
            return

        selected_indices = variable_list.curselection()
        if not selected_indices:
            messagebox.showwarning(
                "Select variables",
                "Select at least one variable to export.",
                parent=window,
            )
            return

        selected_tag_ids = {
            tag_options[index][0]
            for index in selected_indices
        }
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
            title="Save exported tag logging data",
            initialdir=str(database_path.parent),
            initialfile=f"{database_path.stem}_ExportTagLogging.xlsx",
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
        variable_list.configure(state="disabled")
        start_entry.configure(state="disabled")
        end_entry.configure(state="disabled")
        status_label.configure(text="Exporting selected variables. Please wait...")

        def export_in_background():
            try:
                result = export_database(
                    database_path,
                    Path(output_path),
                    selected_tag_ids,
                    start_datetime,
                    end_datetime,
                )
            except (OSError, sqlite3.Error, RuntimeError, ValueError) as error:
                window.after(0, finish_export, None, error, output_path)
            else:
                window.after(0, finish_export, result, None, output_path)

        threading.Thread(target=export_in_background, daemon=True).start()

    choose_button = tk.Button(
        controls,
        text="Select main database...",
        command=select_main_database,
    )
    choose_button.pack(side="left")
    select_all_button = tk.Button(
        controls,
        text="Select all",
        command=select_all,
    )
    select_all_button.pack(side="left", padx=(8, 0))
    clear_button = tk.Button(
        controls,
        text="Clear selection",
        command=clear_selection,
    )
    clear_button.pack(side="left", padx=(8, 0))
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
            "Launch the variable-selection interface when no database is provided, "
            "or export LoggedProcessValue rows from a main database and its "
            "referenced archives. Sheets split after 1,000,000 data rows."
        )
    )
    parser.add_argument(
        "database",
        nargs="?",
        type=Path,
        help="Path to the main tag logging database (launches the interface when omitted)",
    )
    parser.add_argument(
        "output",
        nargs="?",
        type=Path,
        help="Excel output path (defaults to the database name with .xlsx)",
    )
    args = parser.parse_args()

    if args.database is None and args.output is None:
        try:
            run_gui()
        except RuntimeError as error:
            parser.exit(1, f"Error: {error}\n")
        return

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
