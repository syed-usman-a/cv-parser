import unittest
from collections import defaultdict, deque
from pathlib import Path
from unittest.mock import MagicMock, Mock, call, patch

import applicant_gui as gui


class ApplicantGuiTests(unittest.TestCase):
    def setUp(self):
        elements = defaultdict(Mock)
        self.window = MagicMock()
        self.window.__getitem__.side_effect = elements.__getitem__
        self.elements = elements
        self.elements["-QUEUE-"].get_indexes.return_value = ()
        self.completed = deque()
        self.window.perform_long_operation.side_effect = (
            lambda work, event: self.completed.append({event: work()})
        )

    def run_events(self, *events):
        def read_events():
            for event in events:
                if event == "-PARSED-":
                    yield event, self.completed.popleft()
                elif isinstance(event, tuple):
                    yield event
                else:
                    yield event, {}
            yield gui.sg.WINDOW_CLOSE_ATTEMPTED_EVENT, {}

        self.window.read.side_effect = read_events()
        gui.run(self.window)
        self.window.close.assert_called_once()

    def test_parse_display_and_export_in_queue_order(self):
        rows = [["Ava Stone", "2025550101", "Engineer", "Golden Visa"], ["Not stated"] * 4]
        diagnostics = [(2, "pdf_read_error", "PDF", None, "Could not open résumé.")]
        with (
            patch.object(gui.sg, "popup_get_file", side_effect=[
                ("Ava; Stone.PDF", "second.eml", "second.eml"), None, "review.xlsx",
            ]),
            patch.object(gui, "parse_files", return_value=(rows, diagnostics)) as parse,
            patch.object(gui, "write_workbook") as export,
        ):
            self.run_events(
                "-ADD-", "-PARSE-", "-PARSED-", ("-DIAGNOSTICS-", {"-DIAGNOSTICS-": [0]}),
                "-ADD-", "-EXPORT-",
            )

        parse.assert_called_once_with((Path("Ava; Stone.PDF"), Path("second.eml")))
        self.elements["-QUEUE-"].update.assert_called_once_with(["1. Ava; Stone.PDF", "2. second.eml"])
        self.elements["-APPLICANTS-"].update.assert_called_with([(1, *rows[0]), (2, *rows[1])])
        self.elements["-DIAGNOSTICS-"].update.assert_called_with([
            (2, "pdf_read_error", "PDF", "", "Could not open résumé."),
        ])
        self.elements["-DETAIL-"].update.assert_called_with("Could not open résumé.")
        export.assert_called_once_with(Path("review.xlsx"), rows, diagnostics)

    def test_removal_clears_results_and_requires_reparsing(self):
        self.elements["-QUEUE-"].get_indexes.return_value = (0,)
        with (
            patch.object(gui.sg, "popup_get_file", return_value=("first.pdf", "second.eml")),
            patch.object(gui, "parse_files", return_value=([], [])) as parse,
            patch.object(gui, "write_workbook") as export,
        ):
            self.run_events("-ADD-", "-PARSE-", "-PARSED-", "-REMOVE-", "-EXPORT-", "-PARSE-", "-PARSED-")

        self.assertEqual(parse.call_args_list, [
            call((Path("first.pdf"), Path("second.eml"))), call((Path("second.eml"),)),
        ])
        self.elements["-QUEUE-"].update.assert_called_with(["1. second.eml"])
        self.elements["-APPLICANTS-"].update.assert_called_with([])
        export.assert_not_called()

    def test_export_can_be_retried_after_a_save_error(self):
        diagnostics = [(1, "pdf_read_error", "PDF", 1, "Could not read file.")]
        with (
            patch.object(gui.sg, "popup_get_file", side_effect=[("one.pdf",), "locked.xlsx", "review.xlsx"]),
            patch.object(gui, "parse_files", return_value=([], diagnostics)),
            patch.object(gui, "write_workbook", side_effect=[PermissionError("File is open"), None]) as export,
        ):
            self.run_events("-ADD-", "-PARSE-", "-PARSED-", "-EXPORT-", "-EXPORT-")

        self.elements["-STATUS-"].update.assert_any_call("Could not save the workbook. File is open")
        self.elements["-STATUS-"].update.assert_called_with("Saved review.xlsx")
        self.assertEqual(export.call_args_list, [
            call(Path("locked.xlsx"), [], diagnostics), call(Path("review.xlsx"), [], diagnostics),
        ])


if __name__ == "__main__":
    unittest.main()
