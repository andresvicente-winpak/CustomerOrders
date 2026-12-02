import io
import os
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

import openpyxl

import OIS100A_load as app


class OrderLoaderTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.output = Path(self.directory.name)
        patcher = patch.object(app, "OUTPUT_DIR", self.output)
        patcher.start()
        self.addCleanup(patcher.stop)
        for attribute, value in [("SELECTED_WORKBOOK", None), ("select_workbook_dialog", lambda: True)]:
            patcher = patch.object(app, attribute, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def workbook(self, name="OIS100A_Populated.xlsx"):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        head = wb.create_sheet("API_OIS100MI_AddBatchHead")
        head.append(["OFNO", "OTHER", "ORNO"])
        head.append(["Description"])
        head.append(["yes"])
        head.append(["00012", "keep", "00991"])
        head.append(["00013", "keep", "00992"])
        head.append(["00014", "keep", None])
        for name_suffix in ["AddBatchHeadChg", "AddBatchLine", "AddBatchText", "Confirm"]:
            ws = wb.create_sheet("API_OIS100MI_" + name_suffix)
            ws.append(["MESSAGE", "ORNO", "OTHER"])
            ws.append(["Description"])
            ws.append(["no", "yes", "yes"])
            if name_suffix != "Confirm":
                for number in ["00013", "00012", "00012", "00014"]:
                    ws.append([None, number, "untouched"])
        path = self.output / name
        wb.save(path)
        wb.close()
        return path

    def copy(self):
        with redirect_stdout(io.StringIO()):
            return app.copy_temp_order_numbers()

    def test_matches_original_orders_and_populates_confirm_as_text(self):
        path = self.workbook()
        before = path.read_bytes()
        self.assertEqual(self.copy(), path)
        wb = openpyxl.load_workbook(path)
        try:
            for suffix in ["AddBatchHeadChg", "AddBatchLine", "AddBatchText"]:
                ws = wb["API_OIS100MI_" + suffix]
                self.assertEqual([ws.cell(r, 2).value for r in range(4, 8)],
                                 ["00992", "00991", "00991", "00014"])
                self.assertEqual(ws.cell(4, 3).value, "untouched")
                self.assertEqual(ws.cell(4, 2).data_type, "s")
                self.assertEqual(ws.cell(4, 2).number_format, "@")
            confirm = wb["API_OIS100MI_Confirm"]
            self.assertEqual([confirm.cell(r, 2).value for r in range(4, 6)], ["00991", "00992"])
            self.assertEqual(wb["API_OIS100MI_AddBatchHead"].cell(4, 1).value, "00012")
        finally:
            wb.close()
        backups = list((self.output / "backups").glob("*.xlsx"))
        self.assertEqual(len(backups), 1)
        self.assertEqual(backups[0].read_bytes(), before)
        after = path.read_bytes()
        self.copy()
        self.assertEqual(path.read_bytes(), after)
        self.assertEqual(len(list((self.output / "backups").glob("*.xlsx"))), 1)

    def test_no_results_leaves_file_unchanged(self):
        path = self.workbook()
        wb = openpyxl.load_workbook(path)
        wb.active.cell(4, 3).value = None
        wb.active.cell(5, 3).value = None
        wb.save(path)
        wb.close()
        before = path.read_bytes()
        self.assertIsNone(self.copy())
        self.assertEqual(path.read_bytes(), before)

    def test_conflicting_results_fail_without_saving(self):
        path = self.workbook()
        wb = openpyxl.load_workbook(path)
        wb.active.append(["00012", "keep", "different"])
        wb.save(path)
        wb.close()
        before = path.read_bytes()
        with self.assertRaisesRegex(ValueError, "conflicting"):
            self.copy()
        self.assertEqual(path.read_bytes(), before)

    def test_missing_sheet_fails_without_saving(self):
        path = self.workbook()
        wb = openpyxl.load_workbook(path)
        del wb["API_OIS100MI_AddBatchText"]
        wb.save(path)
        wb.close()
        before = path.read_bytes()
        with self.assertRaisesRegex(ValueError, "Missing sheet"):
            self.copy()
        self.assertEqual(path.read_bytes(), before)

    def test_save_failure_preserves_original(self):
        path = self.workbook()
        before = path.read_bytes()
        with patch.object(app.os, "replace", side_effect=PermissionError("Workbook is open")):
            with self.assertRaises(PermissionError):
                self.copy()
        self.assertEqual(path.read_bytes(), before)
        self.assertEqual(list(self.output.glob(".ois100_*")), [])

    def test_uses_modification_time_not_revision_number(self):
        older = self.workbook("OIS100A_Populated_rev99.xlsx")
        newer = self.workbook("OIS100A_Populated_rev1.xlsx")
        os.utime(older, (100, 100))
        os.utime(newer, (200, 200))
        (self.output / "~$OIS100A_Populated.xlsx").write_text("Excel lock")
        self.assertEqual(app.newest_output_workbook(), newer)

    def test_menu_recovers_and_quits(self):
        with patch("builtins.input", side_effect=["bad", "2", "1", "3"]), \
                patch.object(app, "populate_all_sheets") as populate, \
                redirect_stdout(io.StringIO()) as messages:
            app.main()
        populate.assert_called_once()
        self.assertIn("Run option 1 first", messages.getvalue())
        self.assertIn("Goodbye", messages.getvalue())

    def test_menu_survives_operation_failure_and_eof(self):
        with patch("builtins.input", side_effect=["1", EOFError()]), \
                patch.object(app, "populate_all_sheets", side_effect=ValueError("Bad input")), \
                redirect_stdout(io.StringIO()) as messages:
            app.main()
        self.assertIn("Bad input", messages.getvalue())
        self.assertIn("Input closed", messages.getvalue())

    def test_selected_file_overrides_newest_file(self):
        selected = self.workbook("OIS100_selected.xlsx")
        newer = self.workbook("OIS100_newer.xlsx")
        os.utime(selected, (100, 100))
        os.utime(newer, (200, 200))
        before = newer.read_bytes()
        with patch.object(app, "SELECTED_WORKBOOK", selected):
            self.assertEqual(self.copy(), selected)
        self.assertEqual(newer.read_bytes(), before)

    def test_cancelled_picker_exits_before_menu(self):
        with patch.object(app, "select_workbook_dialog", return_value=False), \
                patch("builtins.input") as menu_input:
            app.main()
        menu_input.assert_not_called()

    def test_option_one_selects_the_created_workbook(self):
        path = self.output / "OIS100_created.xlsx"
        with patch("builtins.input", side_effect=["1", "2", "3"]), \
                patch.object(app, "populate_all_sheets", return_value=path), \
                patch.object(app, "copy_temp_order_numbers") as copy, \
                redirect_stdout(io.StringIO()):
            app.main()
        copy.assert_called_once()
        self.assertEqual(app.SELECTED_WORKBOOK, path)


class StartupDialogTests(unittest.TestCase):
    def test_picker_sets_selected_file_and_working_directory(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "OIS100_selected.xlsx"
            path.touch()
            with patch("tkinter.Tk") as root, \
                    patch("tkinter.filedialog.askopenfilename", return_value=str(path)), \
                    patch.object(app, "SELECTED_WORKBOOK", None), \
                    patch.object(app, "OUTPUT_DIR", app.OUTPUT_DIR), \
                    redirect_stdout(io.StringIO()):
                self.assertTrue(app.select_workbook_dialog())
                self.assertEqual(app.SELECTED_WORKBOOK, path.resolve())
                self.assertEqual(app.OUTPUT_DIR, path.parent.resolve())
                root.return_value.destroy.assert_called_once()

    def test_picker_cancel_keeps_current_configuration(self):
        previous = app.OUTPUT_DIR
        with patch("tkinter.Tk") as root, \
                patch("tkinter.filedialog.askopenfilename", return_value=""), \
                redirect_stdout(io.StringIO()):
            self.assertFalse(app.select_workbook_dialog())
        self.assertEqual(app.OUTPUT_DIR, previous)
        root.return_value.destroy.assert_called_once()


if __name__ == "__main__":
    unittest.main()
