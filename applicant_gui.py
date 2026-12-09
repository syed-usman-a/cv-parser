"""Queue local applications, review extracted fields, and export to Excel."""

import os
import sys
import tkinter
from _tkinter import TCL_VERSION, TK_VERSION
from pathlib import Path

from applicant_inputs import parse_files
from extract_applicants import FIELDS, write_workbook


INPUT_FILE_TYPES = (("Applications", "*.pdf *.eml"), ("PDF files", "*.pdf"), ("Email files", "*.eml"))
WORKBOOK_FILE_TYPES = (("Excel workbook", "*.xlsx"),)
DIAGNOSTIC_HEADINGS = ("Input #", "Diagnostic", "Field", "PDF page", "Detail")


def _load_gui_library():
    # FreeSimpleGUI initializes Tcl during import. Probe without opening a window.
    try:
        tkinter.Tcl()
    except tkinter.TclError as error:
        if "Can't find a usable init.tcl" not in str(error) or "TCL_LIBRARY" in os.environ:
            raise

        libraries = Path(sys.base_prefix) / "tcl"
        tcl_path = libraries / f"tcl{TCL_VERSION}"
        if not (tcl_path / "init.tcl").is_file():
            raise

        os.environ["TCL_LIBRARY"] = str(tcl_path)
        tk_path = libraries / f"tk{TK_VERSION}"
        if "TK_LIBRARY" not in os.environ and (tk_path / "tk.tcl").is_file():
            os.environ["TK_LIBRARY"] = str(tk_path)

    import FreeSimpleGUI

    return FreeSimpleGUI


sg = _load_gui_library()


def build_window():
    sg.theme("LightGrey1")
    table_options = dict(
        values=[], auto_size_columns=False, justification="left", num_rows=9,
        vertical_scroll_only=False, expand_x=True, expand_y=True,
    )
    applicants_tab = sg.Tab("Applicants", [[sg.Table(
        headings=("Input #", *FIELDS), col_widths=(8, 28, 22, 34, 25),
        key="-APPLICANTS-", **table_options,
    )]], expand_x=True, expand_y=True)
    diagnostics_tab = sg.Tab("Diagnostics", [
        [sg.Table(
            headings=DIAGNOSTIC_HEADINGS, col_widths=(8, 24, 14, 9, 62),
            key="-DIAGNOSTICS-", enable_events=True, **table_options,
        )],
        [sg.Multiline(
            "", size=(80, 4), key="-DETAIL-", disabled=True, expand_x=True,
            tooltip="Select a diagnostic to read its full detail.",
        )],
    ], expand_x=True, expand_y=True)
    layout = [
        [sg.Text("Application files", font=("Segoe UI", 12, "bold"))],
        [sg.Button("Add files…", key="-ADD-"), sg.Button("Remove selected", key="-REMOVE-", disabled=True),
         sg.Button("Parse files", key="-PARSE-", disabled=True),
         sg.Button("Export workbook…", key="-EXPORT-", disabled=True)],
        [sg.Listbox(
            [], size=(80, 5), key="-QUEUE-", select_mode=sg.LISTBOX_SELECT_MODE_EXTENDED,
            enable_events=True, horizontal_scroll=True, expand_x=True,
        )],
        [sg.TabGroup([[applicants_tab, diagnostics_tab]], expand_x=True, expand_y=True)],
        [sg.Text("Add PDF or EML files to begin.", key="-STATUS-", expand_x=True)],
    ]
    return sg.Window(
        "Applicant CV Parser", layout, resizable=True, margins=(14, 12),
        enable_close_attempted_event=True,
    )


def parse_batch(paths):
    try:
        return parse_files(paths), None
    except Exception as error:
        return None, error


def show_results(window, results):
    rows, diagnostics = results if results is not None else ([], [])
    window["-APPLICANTS-"].update([(number, *row) for number, row in enumerate(rows, 1)])
    window["-DIAGNOSTICS-"].update([
        (number, code, field, "" if page is None else page, detail)
        for number, code, field, page, detail in diagnostics
    ])
    window["-DETAIL-"].update("")


def run(window):
    paths = []
    results = None
    busy = False
    close_requested = False
    status = window["-STATUS-"]
    try:
        while True:
            event, values = window.read()
            if event == sg.WIN_CLOSED:
                break
            if event == sg.WINDOW_CLOSE_ATTEMPTED_EVENT:
                if not busy:
                    break
                close_requested = True
                status.update("Closing when parsing finishes…")
                continue

            if event == "-PARSED-":
                if close_requested:
                    break
                busy = False
                results, error = values[event]
                if error is None:
                    show_results(window, results)
                    rows, diagnostics = results
                    status.update(f"Applicant rows: {len(rows)}   Diagnostics: {len(diagnostics)}")
                else:
                    status.update(f"Could not parse files. {error}")
            elif busy:
                continue
            elif event in ("-ADD-", "-REMOVE-"):
                if event == "-ADD-":
                    selection = sg.popup_get_file(
                        "Add application files", no_window=True, multiple_files=True,
                        file_types=INPUT_FILE_TYPES,
                    )
                    if isinstance(selection, str):
                        selection = (selection,)
                    added = [Path(name) for name in (selection or ())]
                    updated = list(dict.fromkeys([*paths, *added]))
                else:
                    indexes = set(window["-QUEUE-"].get_indexes())
                    updated = [path for index, path in enumerate(paths) if index not in indexes]
                if updated != paths:
                    paths = updated
                    results = None
                    window["-QUEUE-"].update([f"{number}. {path}" for number, path in enumerate(paths, 1)])
                    show_results(window, None)
                    status.update(f"Files queued: {len(paths)}" if paths else "Add PDF or EML files to begin.")
            elif event == "-PARSE-" and paths:
                results = None
                show_results(window, None)
                busy = True
                status.update(f"Parsing {len(paths)} file(s)…")
                batch = tuple(paths)
                window.perform_long_operation(lambda: parse_batch(batch), "-PARSED-")
            elif event == "-DIAGNOSTICS-" and results is not None:
                selected = values[event]
                window["-DETAIL-"].update(results[1][selected[0]][-1] if selected else "")
            elif event == "-EXPORT-" and results is not None:
                filename = sg.popup_get_file(
                    "Export workbook", no_window=True, save_as=True,
                    default_path="applicants.xlsx", default_extension=".xlsx", file_types=WORKBOOK_FILE_TYPES,
                )
                if filename:
                    path = Path(filename)
                    if path.suffix.lower() != ".xlsx":
                        status.update("Choose an .xlsx filename to export the workbook.")
                    else:
                        try:
                            write_workbook(path, *results)
                        except OSError as error:
                            status.update(f"Could not save the workbook. {error}")
                        else:
                            status.update(f"Saved {path.name}")

            window["-ADD-"].update(disabled=busy)
            window["-REMOVE-"].update(disabled=busy or not window["-QUEUE-"].get_indexes())
            window["-PARSE-"].update(disabled=busy or not paths)
            window["-EXPORT-"].update(disabled=busy or results is None)
    finally:
        window.close()


def main():
    run(build_window())


if __name__ == "__main__":
    main()
