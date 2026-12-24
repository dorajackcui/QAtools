import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import Workbook
from PySide6.QtCore import QCoreApplication, QEvent, QMimeData, QPoint, Qt, QUrl
from PySide6.QtGui import QAction, QContextMenuEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox

from toolshub_gui import ToolshubApp
from tools.qt_gui_common import PathPicker


class PathPickerTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.path = self.root / "待译 文件.xlsx"
        book = Workbook()
        try:
            book.create_sheet("Data").append(["Source", "Target"])
            book.active = 1
            book.save(self.path)
        finally:
            book.close()
        # Keep the user's real clipboard intact, including non-text formats.
        self.data = QMimeData()
        clipboard = self.enterContext(patch("tools.qt_gui_common.QApplication.clipboard"))
        clipboard.return_value.mimeData.return_value = self.data
        self.enterContext(patch("tools.workflow.gui_options.default_header_aliases_path",
                                return_value=self.root / "aliases.json"))
        self.enterContext(patch("tools.tb_projects.default_tb_projects_path",
                                return_value=self.root / "projects.json"))
        self.errors = self.enterContext(patch.object(QMessageBox, "critical"))
        self.exceptions = self.enterContext(patch("sys.excepthook"))
        self.window = ToolshubApp(show_window=False)
        self.addCleanup(self.dispose)

    def dispose(self):
        self.window.close()
        self.window.deleteLater()
        QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
        self.exceptions.assert_not_called()

    def paste(self, picker, path):
        self.data.setText(f'  "{path}"\r\n')
        QTest.keyClick(picker.line_edit, Qt.Key.Key_V, Qt.KeyboardModifier.ControlModifier)
        self.assertEqual(picker.path(), str(path))
        self.assertEqual(picker.line_edit.toolTip(), str(path))

    def test_paste_replaces_saved_path_and_previews_once_then_clears_stale_state(self):
        page = self.window.tool_frames["workflow"]
        page.run_in_background = Mock()
        picker = page.input_picker
        picker.set_path("old.xlsx")
        page.last_workflow_output_path = "old-report.xlsx"
        page.open_report_button.setEnabled(True)
        page.run_in_background.assert_not_called()
        self.paste(picker, self.path)
        QTest.keyClick(picker.line_edit, Qt.Key.Key_Return)
        page.run_in_background.assert_called_once()
        self.assertEqual(page.run_in_background.call_args.kwargs["args"], (str(self.path), "Data"))
        self.assertEqual(page.sheet.currentText(), "Data")
        self.assertIn(self.path.name, page.output_preview.text())
        self.assertFalse(page.open_report_button.isEnabled())
        page.input_preview.dialog.reject()
        picker.line_edit.selectAll()
        QTest.keyClick(picker.line_edit, Qt.Key.Key_Backspace)
        QTest.keyClick(picker.line_edit, Qt.Key.Key_Return)
        self.assertEqual(picker.path(), "")
        self.assertEqual(page.sheet.count(), 0)
        self.assertEqual(page.output_preview.text(), "")
        page.run_in_background.assert_called_once()
        self.errors.assert_not_called()

    def test_typed_paths_are_confirmed_on_enter_or_focus_loss_without_per_key_reads(self):
        picker = PathPicker("输入")
        self.addCleanup(picker.close)
        picker.show()
        picker.line_edit.setFocus()
        self.app.processEvents()
        selected = Mock()
        picker.path_selected.connect(selected)
        QTest.keyClicks(picker.line_edit, "sample.xlsx")
        selected.assert_not_called()
        QTest.keyClick(picker.line_edit, Qt.Key.Key_Return)
        picker.choose_button.setFocus()
        selected.assert_called_once_with("sample.xlsx")
        picker.line_edit.setFocus()
        picker.line_edit.selectAll()
        QTest.keyClicks(picker.line_edit, "other.xlsx")
        picker.choose_button.setFocus()
        self.assertEqual(selected.call_count, 2)
        selected.assert_called_with("other.xlsx")
        picker.set_path("restored.xlsx")
        picker.line_edit.editingFinished.emit()
        self.assertEqual(selected.call_count, 2)

    def test_context_menu_paste_and_local_file_url(self):
        picker = self.window.tool_frames["workflow"].angle_config
        picker.set_path("old.json")
        path = self.root / "过滤 规则.json"
        self.data.setText(f'"{path}"')
        edit = picker.line_edit
        edit.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Reason.Mouse, QPoint(), QPoint()))
        menu = self.app.activePopupWidget()
        self.assertIsNotNone(menu)
        try:
            # The native menu checks the real system clipboard before our slot runs.
            action = menu.findChild(QAction, "edit-paste")
            action.setEnabled(True)
            action.trigger()
            self.assertEqual(picker.path(), str(path))
        finally:
            menu.close()
        self.data.setUrls([QUrl.fromLocalFile(str(self.path))])
        edit.paste()
        self.assertEqual(Path(picker.path()), self.path)

    def test_workbook_and_folder_paste_run_the_normal_selection_steps(self):
        pages = self.window.tool_frames
        pages["workflow"].history_start_row.setValue(4)
        for key, picker_name, sheet_name in (
            ("workflow", "history_picker", "history_sheet"),
            ("french_nbsp", "input_picker", "sheet"),
            ("excel_batcher", "split_input", "split_sheet"),
            ("xbench_report", "input_picker", "sheet"),
        ):
            with self.subTest(tool=key):
                page = pages[key]
                page.run_in_background = Mock()
                self.paste(getattr(page, picker_name), self.path)
                self.assertEqual(getattr(page, sheet_name).currentText(), "Data")
                if key in ("workflow", "french_nbsp"):
                    page.run_in_background.assert_called_once()
                    self.assertEqual(page.run_in_background.call_args.kwargs["args"][0], str(self.path))
                    (page.history_preview if key == "workflow" else page.input_preview).dialog.reject()
        self.assertEqual(pages["workflow"].history_start_row.value(), 4)
        for key in ("phraseloom", "file_grouping", "column_tools", "untranslated_stats"):
            with self.subTest(tool=key):
                page = pages[key]
                page.run_in_background = Mock()
                path = self.path if key == "phraseloom" else self.root
                self.paste(page.input_preview.picker, path)
                page.run_in_background.assert_called_once()
                self.assertEqual(page.run_in_background.call_args.kwargs["args"][0], str(path))
                page.input_preview.dialog.reject()
        self.errors.assert_not_called()

    def test_invalid_replacement_does_not_keep_old_sheet_or_preview(self):
        page = self.window.tool_frames["xbench_report"]
        self.paste(page.input_picker, self.path)
        self.assertTrue(page.sheet.count())
        self.paste(page.input_picker, self.root / "missing.xlsx")
        self.errors.assert_called_once()
        self.assertEqual(page.sheet.count(), 0)
        self.assertEqual(page.preview.text(), "")

    def test_sync_preflight_and_explicit_output_are_preserved(self):
        page = self.window.tool_frames["content_sync"].master_to_target_page
        page.run_in_background = Mock()
        self.paste(page.output_picker, self.root / "new")
        page.run_in_background.assert_not_called()
        self.paste(page.master_picker, self.path)
        self.assertEqual(page.run_in_background.call_args.kwargs["args"], (str(self.path),))
        page._set_busy(False)
        self.paste(page.target_picker, self.root)
        call = page.run_in_background.call_args.kwargs
        self.assertEqual(call["args"], (str(self.root),))
        self.assertEqual(call["kwargs"]["master"], str(self.path))
        self.assertEqual(call["kwargs"]["output"], str(self.root / "new"))

    def test_pasting_source_suggests_output_without_replacing_a_custom_path(self):
        page = self.window.tool_frames["file_collector"]
        self.paste(page.source_picker, self.root)
        self.assertEqual(page.output_picker.path(), str(self.root) + "_selected")
        self.paste(page.output_picker, self.root / "custom")
        self.paste(page.source_picker, self.root / "source")
        self.assertEqual(page.output_picker.path(), str(self.root / "custom"))


if __name__ == "__main__":
    unittest.main()
