from __future__ import annotations

import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt  # noqa: E402
from PySide6.QtGui import QCloseEvent  # noqa: E402
from PySide6.QtWidgets import (  # noqa: E402
    QApplication,
    QDialog,
    QFrame,
    QLabel,
    QLineEdit,
    QStackedWidget,
    QToolButton,
)

from toolshub_gui import (  # noqa: E402
    SIDEBAR_WIDTH,
    TOOL_GROUPS,
    ToolshubApp,
    _acquire_gui_instance_lock,
    build_argument_parser,
    calculate_initial_window_size,
    main,
)
from tools.header_aliases import HeaderAliasStore  # noqa: E402
from tools.qt_gui_common import (  # noqa: E402
    ACCENT_COLOR,
    ACCENT_FOREGROUND_COLOR,
    APP_BACKGROUND,
    CONTROL_BORDER_COLOR,
    FOCUS_COLOR,
    MUTED_TEXT_COLOR,
    PRIMARY_COLOR,
    PathPicker,
    TEXT_COLOR,
    configure_qt_application,
)
from tools.qt_pages import (  # noqa: E402
    FrenchNbspPage,
    PhraseLoomPage,
    SettingsPage,
    WorkflowPage,
)
from tools.tb_projects import TbProject  # noqa: E402
from tools.sidebar import DEFAULT_VISIBLE, SidebarPreferences  # noqa: E402


class ToolshubLayoutTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.qt_app = QApplication.instance() or QApplication([])
        configure_qt_application(cls.qt_app)

    def setUp(self) -> None:
        config_dir = tempfile.TemporaryDirectory()
        self.addCleanup(config_dir.cleanup)
        self.config_dir = Path(config_dir.name)
        self.enterContext(patch(
            "tools.sidebar.default_header_aliases_path",
            return_value=self.config_dir / "header_aliases.json",
        ))
        self.enterContext(patch(
            "tools.workflow.gui_options.default_header_aliases_path",
            return_value=self.config_dir / "header_aliases.json",
        ))
        self.enterContext(patch(
            "tools.tb_projects.default_tb_projects_path",
            return_value=self.config_dir / "tb_projects.json",
        ))

    def make_app(self) -> ToolshubApp:
        return ToolshubApp(show_window=False)

    def test_initial_window_size_adds_breathing_room(self) -> None:
        self.assertEqual(
            calculate_initial_window_size(
                requested_width=1238,
                requested_height=725,
                screen_width=1920,
                screen_height=1080,
            ),
            (1254, 741),
        )

    def test_initial_window_size_uses_compact_default_floor(self) -> None:
        self.assertEqual(
            calculate_initial_window_size(
                requested_width=960,
                requested_height=500,
                screen_width=1920,
                screen_height=1080,
            ),
            (1000, 660),
        )

    def test_initial_window_size_stays_within_available_screen(self) -> None:
        self.assertEqual(
            calculate_initial_window_size(
                requested_width=1500,
                requested_height=900,
                screen_width=1366,
                screen_height=768,
            ),
            (1286, 688),
        )

    def test_theme_uses_yizhi_reference_roles(self) -> None:
        self.assertEqual(APP_BACKGROUND, "#ffffff")
        self.assertEqual(TEXT_COLOR, "#2f2f2c")
        self.assertEqual(MUTED_TEXT_COLOR, "#707068")
        self.assertEqual(ACCENT_COLOR, "#d97757")
        self.assertEqual(CONTROL_BORDER_COLOR, "#deded8")
        self.assertEqual(FOCUS_COLOR, "#2383e2")
        self.assertEqual(PRIMARY_COLOR, "#b45b3c")
        self.assertEqual(ACCENT_FOREGROUND_COLOR, "#ffffff")

    def test_smoke_test_builds_complete_app_without_showing_window(self) -> None:
        receiver = Mock()
        receiver.start.return_value = False
        with patch("toolshub_gui.WorkflowFileReceiver", return_value=receiver):
            self.assertEqual(main(["--smoke-test"]), 0)
        receiver.close.assert_called()

    def test_navigation_only_exposes_top_level_workflows_and_utilities(self) -> None:
        grouped_tools = {
            group.title: [tool.title for tool in group.tools]
            for group in TOOL_GROUPS
        }
        self.assertEqual(grouped_tools["常用流程"], ["一键质量检查", "PhraseLoom", "内容同步"])
        self.assertEqual(list(grouped_tools), ["常用流程", "文件与表格", "翻译辅助"])
        self.assertEqual(grouped_tools["文件与表格"], ["兼容性重存", "列操作", "Batch 拆分", "合并表格", "同名文件替换", "文件提取", "文件分组"])
        self.assertEqual(
            grouped_tools["翻译辅助"],
            ["法语 NBSP 恢复", "未翻译统计", "Xbench QA 转换"],
        )

    def test_sidebar_defaults_live_changes_persistence_and_reset(self) -> None:
        window = self.make_app()
        self.addCleanup(window.close)
        window.show()
        window.nav_buttons["settings"].click()
        settings = window.current_tool_frame
        tab = settings.sidebar_tab
        settings.tabs.setCurrentWidget(tab)
        self.qt_app.processEvents()
        hidden = {"phraseloom", "french_nbsp", "xbench_report"}
        self.assertEqual({key for key, button in window.nav_buttons.items() if not button.isVisible()}, hidden)
        self.assertEqual(set(tab.checkboxes), set(window.tools_by_key) - {"settings"})
        self.assertEqual({key for key, check in tab.checkboxes.items() if not check.isChecked()}, hidden)
        self.assertFalse(window.sidebar_preferences.path.exists())
        settings.source_aliases.setPlainText("尚未保存")
        with patch.object(window.tool_frames["workflow"], "detect_main_columns") as detect:
            tab.checkboxes["phraseloom"].click()
            tab.checkboxes["workflow"].click()
            detect.assert_not_called()
        self.assertTrue(window.nav_buttons["phraseloom"].isVisible())
        self.assertFalse(window.nav_buttons["workflow"].isVisible())
        self.assertEqual(set(window.tool_frames), {"workflow", "settings"})
        self.assertEqual(settings.source_aliases.toPlainText(), "尚未保存")
        window.close()

        reopened = self.make_app()
        self.addCleanup(reopened.close)
        self.assertEqual(reopened.current_tool_key, "phraseloom")
        self.assertEqual(set(reopened.tool_frames), {"phraseloom"})
        previous = reopened.current_tool_frame
        reopened.select_tool("settings")
        tab = reopened.current_tool_frame.sidebar_tab
        self.assertFalse(tab.checkboxes["workflow"].isChecked())
        self.assertTrue(tab.checkboxes["phraseloom"].isChecked())
        tab.show_all_button.click()
        self.assertTrue(all(not button.isHidden() for button in reopened.nav_buttons.values()))
        self.assertTrue(all(check.isChecked() for check in tab.checkboxes.values()))
        tab.reset_button.click()
        self.assertEqual(SidebarPreferences().visible, DEFAULT_VISIBLE)
        self.assertEqual({key for key, button in reopened.nav_buttons.items() if button.isHidden()}, hidden)
        reopened.open_tool("phraseloom")
        self.assertIs(reopened.current_tool_frame, previous)
        self.assertTrue(reopened.nav_buttons["phraseloom"].isHidden())

    def test_empty_sidebar_groups_and_recovery_from_settings(self) -> None:
        window = self.make_app()
        self.addCleanup(window.close)
        window.show()
        window.select_tool("settings")
        tab = window.current_tool_frame.sidebar_tab
        for key in ("workflow", "content_sync"):
            tab.checkboxes[key].click()
        self.qt_app.processEvents()
        labels = window.sidebar.findChildren(QLabel)
        dividers = window.sidebar.findChildren(QFrame, "navSectionDivider")
        self.assertEqual([label.text() for label in labels if label.property("role") == "navSection"
                          and label.isVisible()], ["文件与表格", "翻译辅助"])
        self.assertEqual(sum(divider.isVisible() for divider in dividers), 1)
        for check in tab.checkboxes.values():
            if check.isChecked():
                check.click()
        self.assertFalse(any(divider.isVisible() for divider in dividers))
        self.assertTrue(window.nav_buttons["settings"].isVisible())
        self.assertFalse(SidebarPreferences().visible)
        window.close()

        reopened = self.make_app()
        self.addCleanup(reopened.close)
        self.assertEqual(set(reopened.tool_frames), {"settings"})
        settings = reopened.current_tool_frame
        self.assertIs(settings.tabs.currentWidget(), settings.sidebar_tab)
        settings.sidebar_tab.checkboxes["column_tools"].click()
        reopened.nav_buttons["column_tools"].click()
        self.assertEqual(reopened.current_tool_key, "column_tools")
        direct = ToolshubApp(show_window=False, initial_tool="workflow")
        self.addCleanup(direct.close)
        self.assertEqual(direct.current_tool_key, "workflow")
        self.assertTrue(direct.nav_buttons["workflow"].isHidden())
        self.assertEqual(SidebarPreferences().visible, {"column_tools"})

    def test_sidebar_bad_config_defaults_and_save_failure_rolls_back(self) -> None:
        path = self.config_dir / "sidebar.json"
        path.write_text("{", encoding="utf-8")
        window = self.make_app()
        self.addCleanup(window.close)
        self.assertEqual(window.sidebar_preferences.visible, DEFAULT_VISIBLE)
        window.select_tool("settings")
        tab = window.current_tool_frame.sidebar_tab
        self.assertIn("无法读取", tab.status.text())
        tab.reset_button.click()
        self.assertFalse(SidebarPreferences().load_warning)
        with patch.object(Path, "replace", side_effect=PermissionError("无法写入")), \
                patch("tools.qt_settings_page.show_error") as error:
            tab.checkboxes["phraseloom"].click()
        error.assert_called_once()
        self.assertFalse(tab.checkboxes["phraseloom"].isChecked())
        self.assertTrue(window.nav_buttons["phraseloom"].isHidden())
        self.assertEqual(SidebarPreferences().visible, DEFAULT_VISIBLE)
        path.write_text(json.dumps({"version": 1, "visible": {
            "removed": True, "phraseloom": True, "workflow": False, "xbench_report": "false",
        }}), encoding="utf-8")
        self.assertEqual(SidebarPreferences().visible, DEFAULT_VISIBLE - {"workflow"} | {"phraseloom"})

    def test_qt_pages_are_created_on_first_access_and_kept_in_stack(self) -> None:
        window = self.make_app()
        try:
            self.assertIsInstance(window.page_stack, QStackedWidget)
            self.assertEqual(set(window.tool_frames), {"workflow"})
            self.assertEqual(window.page_stack.count(), 1)
            window.preload_pages()
            self.assertEqual(
                set(window.tool_frames),
                {
                    "workflow",
                    "phraseloom",
                    "french_nbsp",
                    "excel_batcher",
                    "excel_merger",
                    "content_sync",
                    "column_tools",
                    "compatibility",
                    "deep_replace",
                    "file_collector",
                    "file_grouping",
                    "untranslated_stats",
                    "xbench_report",
                    "settings",
                },
            )
            self.assertEqual(window.page_stack.count(), 14)
            self.assertIsInstance(window.tool_frames["workflow"], WorkflowPage)
            self.assertIsInstance(window.tool_frames["phraseloom"], PhraseLoomPage)
            self.assertIsInstance(window.tool_frames["settings"], SettingsPage)
        finally:
            window.close()

    def test_shell_and_workflow_actions_use_fixed_compact_action_bar(self) -> None:
        window = self.make_app()
        try:
            window.resize(1000, 660)
            window.show()
            self.qt_app.processEvents()

            workflow = window.tool_frames["workflow"]
            margins = workflow.content_layout.contentsMargins()

            self.assertEqual(window.sidebar.width(), SIDEBAR_WIDTH)
            self.assertEqual(SIDEBAR_WIDTH, 184)
            self.assertEqual(
                (margins.left(), margins.top(), margins.right(), margins.bottom()),
                (2, 2, 6, 2),
            )
            self.assertEqual(workflow.run_button.width(), 136)
            self.assertEqual(workflow.revision_button.width(), 108)
            self.assertEqual(window.title_label.objectName(), "pageTitle")
            self.assertEqual(
                window.nav_buttons["workflow"].property("navItem"),
                True,
            )
            self.assertIsInstance(workflow.term_settings_dialog, QDialog)
            self.assertEqual(
                workflow.term_settings_dialog.objectName(),
                "settingsDialog",
            )
            self.assertFalse(workflow.term_settings_dialog.isVisible())
            self.assertEqual(workflow.action_bar.objectName(), "pageActionBar")
            self.assertEqual(workflow.action_bar.height(), 46)
            self.assertIs(workflow.run_button.parentWidget(), workflow.action_bar)
            self.assertGreaterEqual(
                workflow.action_bar.y(),
                workflow.height() - workflow.action_bar.height() - 1,
            )
            self.assertGreater(
                workflow.run_button.x(),
                workflow.revision_button.x(),
            )

            action_geometry = workflow.action_bar.geometry().getRect()
            workflow.term_settings_button.click()
            self.qt_app.processEvents()

            self.assertTrue(workflow.term_settings_dialog.isVisible())
            self.assertTrue(workflow.term_settings_dialog.isModal())
            with patch("tools.workflow.qt_page._choose_excel", return_value="") as choose:
                workflow.choose_history_file()
            self.assertIs(
                choose.call_args.args[0],
                workflow.term_settings_dialog,
            )
            self.assertEqual(
                workflow.action_bar.geometry().getRect(),
                action_geometry,
            )
            workflow.term_settings_dialog.reject()
        finally:
            window.close()

    def test_small_window_can_reach_rightmost_form_controls(self) -> None:
        window = self.make_app()
        try:
            window.resize(840, 540)
            window.show()
            self.qt_app.processEvents()
            workflow = window.tool_frames["workflow"]
            area = workflow.content_scroll
            button = workflow.input_picker.choose_button
            area.ensureWidgetVisible(button, 0, 0)
            self.qt_app.processEvents()
            corner = button.mapTo(area.viewport(), QPoint(button.width() - 1, 0))
            self.assertGreaterEqual(corner.x(), 0)
            self.assertLess(corner.x(), area.viewport().width())
            self.assertTrue(workflow.action_bar.isVisible())
        finally:
            window.close()

    def test_selecting_a_tool_reuses_persistent_page(self) -> None:
        window = self.make_app()
        try:
            page = window.tool_frames["french_nbsp"]
            window.select_tool("french_nbsp")
            window.select_tool("workflow")
            window.select_tool("french_nbsp")
            self.assertEqual(window.current_tool_key, "french_nbsp")
            self.assertEqual(window.title_label.accessibleName(), "法语 NBSP 恢复")
            self.assertIs(window.current_tool_frame, page)
            self.assertIs(window.page_stack.currentWidget(), page)
            self.assertTrue(window.nav_buttons["french_nbsp"].isChecked())
        finally:
            window.close()

    def test_settings_gear_is_pinned_to_sidebar_bottom(self) -> None:
        window = self.make_app()
        try:
            window.resize(1000, 660)
            window.show()
            self.qt_app.processEvents()

            settings_button = window.nav_buttons["settings"]
            self.assertEqual(settings_button.text(), "⚙  设置")
            self.assertEqual(settings_button.objectName(), "settingsNavButton")
            self.assertGreater(
                settings_button.y(),
                window.nav_buttons["untranslated_stats"].y(),
            )

            settings_button.click()
            self.assertEqual(window.current_tool_key, "settings")
            self.assertEqual(window.title_label.accessibleName(), "设置")
            self.assertTrue(settings_button.isChecked())
        finally:
            window.close()

    def test_saved_header_aliases_refresh_loaded_workbook_columns(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            temp_path = Path(tmp_dir)
            workbook_path = temp_path / "localized.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Data"
            worksheet.append(["SourceFile", "Key", "MsgStr", "Translation", "Source", "Target"])
            workbook.create_sheet("Missing").append(["SourceFile", "TargetFile"])
            workbook.create_sheet("Duplicate").append(
                ["MsgStr", "MSGSTR", "Translation", "TRANSLATION", "Source", "Target"]
            )
            workbook.save(workbook_path)
            workbook.close()
            store = HeaderAliasStore(temp_path / "header_aliases.json")
            window = ToolshubApp(show_window=False, header_alias_store=store)
            try:
                workflow = window.tool_frames["workflow"]
                restorer = window.tool_frames["french_nbsp"]
                settings = window.tool_frames["settings"]
                self.assertIsInstance(workflow, WorkflowPage)
                self.assertIsInstance(settings, SettingsPage)
                workflow.load_input_file(str(workbook_path))
                restorer.load_input_file(str(workbook_path))
                self.assertEqual(workflow.source_column.text(), "E")
                self.assertEqual(workflow.target_column.text(), "F")
                self.assertEqual(restorer.target_column.text(), "F")

                settings.source_aliases.setPlainText("MsgStr")
                settings.target_aliases.setPlainText("Translation")
                settings.save_button.click()
                self.qt_app.processEvents()

                self.assertEqual(workflow.source_column.text(), "C")
                self.assertEqual(workflow.target_column.text(), "D")
                self.assertEqual(restorer.target_column.text(), "D")
                self.assertEqual(store.load().source, ("MsgStr",))
                self.assertEqual(store.load().target, ("Translation",))

                for sheet in ("Missing", "Duplicate"):
                    with self.subTest(sheet=sheet):
                        workflow.sheet.setCurrentText(sheet)
                        restorer.sheet.setCurrentText(sheet)
                        self.assertEqual(workflow.source_column.text(), "")
                        self.assertEqual(workflow.target_column.text(), "")
                        self.assertEqual(restorer.target_column.text(), "")
                        workflow.run_in_background = Mock()
                        with patch("tools.workflow.qt_page.show_error"):
                            workflow.run_selected_tasks()
                        workflow.run_in_background.assert_not_called()

                workflow.sheet.setCurrentText("Data")
                self.assertEqual(workflow.source_column.text(), "C")
                self.assertEqual(workflow.target_column.text(), "D")
            finally:
                window.close()

    def test_all_primary_page_actions_live_in_fixed_action_bars(self) -> None:
        window = self.make_app()
        try:
            action_buttons = (
                window.tool_frames["workflow"].run_button,
                window.tool_frames["phraseloom"].export_button,
                window.tool_frames["french_nbsp"].run_button,
                window.tool_frames["excel_merger"].run_button,
                window.tool_frames["content_sync"].master_to_target_page.run_button,
                window.tool_frames["content_sync"].target_to_master_page.run_button,
                window.tool_frames["column_tools"].run_button,
                window.tool_frames["compatibility"].run_button,
                window.tool_frames["deep_replace"].run_button,
                window.tool_frames["file_collector"].run_button,
                window.tool_frames["untranslated_stats"].run_button,
                window.tool_frames["xbench_report"].run_button,
                window.tool_frames["excel_batcher"].split_button,
                window.tool_frames["excel_batcher"].restore_button,
            )

            for button in action_buttons:
                with self.subTest(button=button.text()):
                    self.assertEqual(
                        button.parentWidget().objectName(),
                        "pageActionBar",
                    )
        finally:
            window.close()

    def test_file_and_directory_paths_are_editable_across_all_pages(self) -> None:
        window = self.make_app()
        try:
            window.preload_pages()
            for key, page in window.tool_frames.items():
                if key == "settings":
                    continue
                with self.subTest(tool=key):
                    pickers = page.findChildren(PathPicker)
                    self.assertTrue(pickers)
                    for picker in pickers:
                        self.assertIsInstance(picker.line_edit, QLineEdit)
                        self.assertFalse(picker.line_edit.isReadOnly())
        finally:
            window.close()

    def test_workflow_optional_tag_config_can_be_cleared(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            workflow.angle_config.set_path(r"C:\configs\tags.json")
            workflow.angle_config.clear()
            self.assertEqual(workflow.angle_config.path(), "")
        finally:
            window.close()

    def test_workflow_groups_quality_checks_and_keeps_reverse_check_optional(self) -> None:
        window = self.make_app()
        try:
            window.resize(1000, 760)
            window.show()
            workflow = window.tool_frames["workflow"]
            self.qt_app.processEvents()

            headings = {
                label.text()
                for label in workflow.findChildren(QLabel)
                if label.objectName() == "sectionTitle"
            }
            labels = {label.text() for label in workflow.findChildren(QLabel)}
            self.assertTrue(
                {
                    "术语与翻译一致性",
                    "内容保真检查",
                    "Target 文本质量",
                }.issubset(headings)
            )
            self.assertEqual(workflow.consistency_check.text(), "同 Source 不同 Target")
            self.assertEqual(
                workflow.target_consistency_check.text(),
                "同 Target 不同 Source",
            )
            self.assertEqual(
                workflow.consistency_check.y(),
                workflow.target_consistency_check.y(),
            )
            self.assertTrue(workflow.consistency_check.isChecked())
            self.assertFalse(workflow.target_consistency_check.isChecked())
            self.assertFalse(workflow.substring_consistency_check.isChecked())
            self.assertEqual(workflow.substring_consistency_check.text(), "子串译文一致性")
            self.assertEqual(
                workflow.substring_consistency_check.mapTo(workflow, QPoint(0, 0)).y(),
                workflow.term_check.mapTo(workflow, QPoint(0, 0)).y(),
            )
            self.assertTrue(workflow.number_check.isChecked())
            self.assertTrue(workflow.url_check.isChecked())
            self.assertIsInstance(workflow.term_settings_button, QToolButton)
            self.assertEqual(workflow.term_settings_button.text(), "")
            self.assertEqual(
                workflow.term_settings_button.arrowType(),
                Qt.ArrowType.DownArrow,
            )
            self.assertEqual(
                workflow.term_settings_button.toolTip(),
                "术语检查设置",
            )
            self.assertEqual(
                workflow.tag_settings_button.toolTip(),
                "Tag / Placeholder 设置",
            )
            self.assertEqual(
                workflow.target_settings_button.toolTip(),
                "Target 文本规范设置",
            )
            for check, button in (
                (workflow.term_check, workflow.term_settings_button),
                (workflow.tag_check, workflow.tag_settings_button),
                (workflow.target_text_check, workflow.target_settings_button),
            ):
                gap = button.mapTo(workflow, QPoint(0, 0)).x() - (
                    check.mapTo(workflow, QPoint(0, 0)).x() + check.width()
                )
                self.assertLessEqual(gap, 12)
            self.assertNotIn("双向文本一致性：", labels)
            self.assertNotIn("常用检查默认开启，可按需调整", labels)
            self.assertNotIn("质量检查项目", labels)
            self.assertNotIn("展开设置", labels)
            self.assertNotIn("收起设置", labels)
            second_column_positions = {
                check.mapTo(workflow, QPoint(0, 0)).x()
                for check in (
                    workflow.target_consistency_check,
                    workflow.line_break_check,
                    workflow.url_check,
                    workflow.target_text_check,
                )
            }
            self.assertEqual(len(second_column_positions), 1)
            separators = [
                frame
                for frame in workflow.findChildren(QFrame)
                if frame.frameShape() == QFrame.Shape.HLine
            ]
            self.assertGreaterEqual(len(separators), 2)

            workflow.set_all_tasks(False)
            self.assertTrue(
                all(
                    not button.isEnabled()
                    for button in (
                        workflow.term_settings_button,
                        workflow.tag_settings_button,
                        workflow.target_settings_button,
                        workflow.substring_settings_button,
                    )
                )
            )
            workflow.set_all_tasks(True)
            self.assertTrue(
                all(
                    button.isEnabled()
                    for button in (
                        workflow.term_settings_button,
                        workflow.tag_settings_button,
                        workflow.target_settings_button,
                        workflow.substring_settings_button,
                    )
                )
            )
        finally:
            window.close()

    def test_tag_modes_are_visually_grouped_and_strictly_exclusive(self) -> None:
        window = self.make_app()
        try:
            window.resize(1000, 660)
            window.show()
            workflow = window.tool_frames["workflow"]
            workflow.tag_settings_button.click()
            self.qt_app.processEvents()

            self.assertTrue(workflow.tag_settings_dialog.isVisible())
            self.assertTrue(workflow.tag_mode_group.exclusive())
            self.assertEqual(workflow.standard_mode.property("segmentedMode"), True)
            self.assertEqual(workflow.memoq_mode.property("segmentedMode"), True)
            self.assertEqual(workflow.tag_mode_group.checkedId(), 0)
            self.assertTrue(workflow.pipe_tag.isChecked())
            self.assertTrue(workflow.pipe_tag.isEnabled())
            self.assertIn("pipe", workflow.selected_tag_types())
            self.assertFalse(workflow.tag_check_order.isChecked())
            self.assertTrue(workflow.tag_check_order.isEnabled())

            workflow.memoq_mode.setChecked(True)
            self.qt_app.processEvents()

            self.assertFalse(workflow.standard_mode.isChecked())
            self.assertTrue(workflow.memoq_mode.isChecked())
            self.assertEqual(workflow.tag_mode_group.checkedId(), 1)
            self.assertTrue(workflow.pipe_tag.isEnabled())
            self.assertEqual(workflow.selected_tag_types(), ("memoq", "pipe"))
            workflow.pipe_tag.setChecked(False)
            self.assertEqual(workflow.selected_tag_types(), ("memoq",))
            workflow.pipe_tag.setChecked(True)
            self.assertTrue(workflow.tag_check_order.isEnabled())
            self.assertTrue(
                all(not check.isEnabled() for check in workflow.standard_tag_checks)
            )
            self.assertFalse(workflow.angle_config.isEnabled())
            self.assertEqual(
                workflow.content_scroll.horizontalScrollBar().maximum(),
                0,
            )

            workflow.standard_mode.setChecked(True)
            self.qt_app.processEvents()

            self.assertFalse(workflow.memoq_mode.isChecked())
            self.assertTrue(
                all(check.isEnabled() for check in workflow.standard_tag_checks)
            )
            self.assertTrue(workflow.angle_config.isEnabled())
        finally:
            window.close()

    def test_substring_settings_defaults_cancel_and_accept(self) -> None:
        window = self.make_app()
        try:
            page = window.tool_frames["workflow"]
            self.assertFalse(page.substring_settings_button.isEnabled())
            self.assertEqual(page.substring_min_cjk_chars.value(), 3)
            self.assertEqual(page.substring_min_other_chars.value(), 2)
            page.substring_consistency_check.setChecked(True)
            page.substring_settings_button.click()
            self.assertTrue(page.substring_settings_dialog.isVisible())
            page.substring_min_cjk_chars.setValue(5)
            page.substring_min_other_chars.setValue(4)
            page.substring_settings_dialog.reject()
            self.assertEqual(page.substring_min_cjk_chars.value(), 3)
            self.assertEqual(page.substring_min_other_chars.value(), 2)
            page.substring_settings_button.click()
            page.substring_min_cjk_chars.setValue(6)
            page.substring_settings_dialog.accept()
            self.assertEqual(page.substring_min_cjk_chars.value(), 6)
        finally:
            window.close()

    def test_old_settings_restore_with_default_substring_thresholds(self) -> None:
        window = self.make_app()
        try:
            page = window.tool_frames["workflow"]
            options = page._capture_options()
            del options["settings"]["substring"]
            options["input"]["source"] = "C"
            page.options_store.save(options)
        finally:
            window.close()
        window = self.make_app()
        try:
            page = window.tool_frames["workflow"]
            self.assertEqual(page.source_column.text(), "C")
            self.assertEqual(page.substring_min_cjk_chars.value(), 3)
            self.assertEqual(page.substring_min_other_chars.value(), 2)
        finally:
            window.close()

    def test_workflow_settings_dialog_cancel_restores_previous_values(self) -> None:
        window = self.make_app()
        try:
            window.resize(1000, 660)
            window.show()
            workflow = window.tool_frames["workflow"]
            workflow.tag_settings_button.click()
            self.qt_app.processEvents()
            workflow.tag_check_order.setChecked(True)
            workflow.pipe_tag.setChecked(False)
            workflow.tag_settings_dialog.reject()
            self.assertFalse(workflow.tag_check_order.isChecked())
            self.assertTrue(workflow.pipe_tag.isChecked())
            workflow.tag_settings_button.click()
            self.qt_app.processEvents()
            workflow.tag_check_order.setChecked(True)
            workflow.pipe_tag.setChecked(False)
            workflow.tag_settings_dialog.accept()
            self.assertTrue(workflow.tag_check_order.isChecked())
            self.assertFalse(workflow.pipe_tag.isChecked())
            workflow.target_settings_button.click()
            self.qt_app.processEvents()

            workflow.abnormal_rule.setChecked(False)
            workflow.edge_spaces_rule.setChecked(False)
            workflow.paired_symbols_rule.setChecked(False)
            workflow.target_settings_dialog.reject()
            self.qt_app.processEvents()

            self.assertTrue(workflow.abnormal_rule.isChecked())
            self.assertTrue(workflow.edge_spaces_rule.isChecked())
            self.assertTrue(workflow.paired_symbols_rule.isChecked())

            workflow.target_settings_button.click()
            self.qt_app.processEvents()
            workflow.abnormal_rule.setChecked(False)
            workflow.target_settings_dialog.accept()
            self.qt_app.processEvents()

            self.assertFalse(workflow.abnormal_rule.isChecked())
        finally:
            window.close()

    def test_remember_options_restores_all_choices_without_reading_workbooks(self) -> None:
        for memoq in (True, False):
            with self.subTest(memoq=memoq):
                window = self.make_app()
                workflow = window.tool_frames["workflow"]
                try:
                    workflow.input_picker.set_path(r"C:\input\本批次.xlsx")
                    workflow._restore_combo(workflow.sheet, ("Sheet1", "Data"), "Data")
                    workflow.source_column.setText("C")
                    workflow.target_column.setText("F")
                    workflow.start_row.setValue(7)
                    checks = tuple(bool(index % 2) == memoq for index in range(len(workflow.task_checks)))
                    for check, checked in zip(workflow.task_checks, checks, strict=True):
                        check.setChecked(checked)
                    workflow.mark_book.setChecked(not memoq)
                    workflow.mark_square.setChecked(memoq)
                    workflow.tb_store.save_project(TbProject(
                        "项目 TB", r"C:\tb\术语.xlsx", "Terms", "D", "H", 5,
                    ))
                    workflow.refresh_tb_projects("项目 TB")
                    workflow.history_picker.set_path(r"C:\tb\术语.xlsx")
                    workflow._restore_combo(workflow.history_sheet, ("Old", "Terms"), "Terms")
                    workflow.history_source.setText("D")
                    workflow.history_target.setText("H")
                    workflow.history_start_row.setValue(5)
                    workflow.memoq_mode.setChecked(memoq)
                    workflow.standard_mode.setChecked(not memoq)
                    workflow.pipe_tag.setChecked(memoq)
                    tag_checks = (True, False, True, False)
                    for check, checked in zip(workflow.standard_tag_checks, tag_checks, strict=True):
                        check.setChecked(checked)
                    workflow.angle_config.set_path(r"C:\configs\tags.json")
                    workflow.tag_check_order.setChecked(True)
                    rule_checks = (False, True, False, True, False)
                    for check, checked in zip(workflow.rule_checks.values(), rule_checks, strict=True):
                        check.setChecked(checked)
                    workflow.substring_min_cjk_chars.setValue(5)
                    workflow.substring_min_other_chars.setValue(4)
                    workflow.remember_options_button.click()
                    self.assertIn("已记住", workflow.status.text())
                    saved_bytes = workflow.options_store.config_path.read_bytes()
                    workflow.set_all_tasks(not memoq)
                    workflow.mark_book.setChecked(memoq)
                    workflow.history_picker.clear()
                    workflow.angle_config.clear()
                    workflow.tag_check_order.setChecked(False)
                    workflow.width_rule.setChecked(False)
                finally:
                    window.close()

                with (
                    patch("tools.workflow.qt_page.list_workbook_sheets") as list_sheets,
                    patch("tools.workflow.qt_page.detect_source_target_columns") as detect_main,
                    patch("tools.workflow.qt_page.detect_history_tb_columns") as detect_history,
                ):
                    restored_window = self.make_app()
                    list_sheets.assert_not_called()
                    detect_main.assert_not_called()
                    detect_history.assert_not_called()
                try:
                    restored = restored_window.tool_frames["workflow"]
                    self.assertEqual(restored.input_picker.path(), r"C:\input\本批次.xlsx")
                    self.assertEqual(restored.sheet.count(), 2)
                    self.assertEqual(restored.sheet.currentText(), "Data")
                    self.assertEqual(restored.source_column.text(), "C")
                    self.assertEqual(restored.target_column.text(), "F")
                    self.assertEqual(restored.start_row.value(), 7)
                    self.assertEqual(restored.substring_min_cjk_chars.value(), 5)
                    self.assertEqual(restored.substring_min_other_chars.value(), 4)
                    self.assertEqual(tuple(check.isChecked() for check in restored.task_checks), checks)
                    self.assertEqual(restored.mark_book.isChecked(), not memoq)
                    self.assertEqual(restored.mark_square.isChecked(), memoq)
                    self.assertEqual(restored.tb_project.currentText(), "项目 TB")
                    self.assertEqual(restored.history_picker.path(), r"C:\tb\术语.xlsx")
                    self.assertEqual(restored.history_sheet.count(), 2)
                    self.assertEqual(restored.history_sheet.currentText(), "Terms")
                    self.assertEqual(restored.history_source.text(), "D")
                    self.assertEqual(restored.history_target.text(), "H")
                    self.assertEqual(restored.history_start_row.value(), 5)
                    self.assertEqual(restored.memoq_mode.isChecked(), memoq)
                    self.assertEqual(tuple(check.isChecked() for check in restored.standard_tag_checks), tag_checks)
                    self.assertEqual(restored.angle_config.path(), r"C:\configs\tags.json")
                    self.assertEqual(restored.angle_config.isEnabled(), not memoq)
                    self.assertTrue(restored.tag_check_order.isChecked())
                    self.assertEqual(restored.pipe_tag.isChecked(), memoq)
                    self.assertEqual(tuple(check.isChecked() for check in restored.rule_checks.values()), rule_checks)
                    for check, button in (
                        (restored.term_check, restored.term_settings_button),
                        (restored.tag_check, restored.tag_settings_button),
                        (restored.target_text_check, restored.target_settings_button),
                    ):
                        self.assertEqual(button.isEnabled(), check.isChecked())
                    self.assertIn("本批次.xlsx", restored.output_preview.text())
                    self.assertEqual(restored.last_workflow_output_path, "")
                    self.assertEqual(restored.options_store.config_path.read_bytes(), saved_bytes)

                    workbook_path = self.config_dir / "new_input.xlsx"
                    workbook = Workbook()
                    try:
                        workbook.active.append(["SourceFile", "SOURCE", "TARGET"])
                        workbook.save(workbook_path)
                    finally:
                        workbook.close()
                    restored.load_input_file(str(workbook_path))
                    self.assertEqual(restored.source_column.text(), "B")
                    self.assertEqual(restored.target_column.text(), "C")
                finally:
                    restored_window.close()

    def test_saved_options_without_pipe_setting_keep_choices_and_enable_pipe(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            workflow.angle_tag.setChecked(False)
            workflow.memoq_mode.setChecked(True)
            options = workflow._capture_options()
            del options["settings"]["tag"]["pipe"]
            workflow.options_store.save(options)
        finally:
            window.close()
        restored_window = self.make_app()
        try:
            restored = restored_window.tool_frames["workflow"]
            self.assertTrue(restored.pipe_tag.isChecked())
            self.assertFalse(restored.angle_tag.isChecked())
            self.assertTrue(restored.memoq_mode.isChecked())
            self.assertEqual(restored.selected_tag_types(), ("memoq", "pipe"))
        finally:
            restored_window.close()

    def test_saved_options_without_order_setting_restore_with_order_disabled(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            options = workflow._capture_options()
            del options["settings"]["tag"]["check_order"]
            workflow.options_store.save(options)
        finally:
            window.close()
        restored_window = self.make_app()
        try:
            self.assertFalse(restored_window.tool_frames["workflow"].tag_check_order.isChecked())
        finally:
            restored_window.close()

    def test_legacy_saved_checks_restore_without_enabling_substring_check(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            options = workflow._capture_options()
            legacy_checks = [False, True, True, False, True, False, True, False, True]
            options["checks"] = legacy_checks
            workflow.options_store.save(options)
            workflow._restore_options(workflow.options_store.load(workflow._capture_options()))
            self.assertEqual(
                tuple(check.isChecked() for check in workflow.task_checks),
                (*legacy_checks, False),
            )
        finally:
            window.close()

    def test_legacy_text_settings_enable_pairing_and_keep_existing_selections(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            options = workflow._capture_options()
            rules = options["settings"]["target"]["rules"]
            del rules["paired-symbols"]
            rules["mixed-width"] = False
            workflow.options_store.save(options)
            workflow._restore_options(workflow.options_store.load(workflow._capture_options()))
            self.assertTrue(workflow.paired_symbols_rule.isChecked())
            self.assertFalse(workflow.width_rule.isChecked())
        finally:
            window.close()

    def test_substring_selection_reaches_background_runner(self) -> None:
        window = self.make_app()
        try:
            window.open_tool("workflow", ["substring-consistency"])
            workflow = window.tool_frames["workflow"]
            workflow.input_picker.set_path("input.xlsx")
            workflow.substring_min_cjk_chars.setValue(6)
            workflow.substring_min_other_chars.setValue(3)
            with patch.object(workflow, "run_in_background") as run:
                workflow.run_selected_tasks()
            kwargs = run.call_args.kwargs["kwargs"]
            self.assertTrue(kwargs["run_substring_consistency_check"])
            self.assertEqual(kwargs["substring_min_cjk_chars"], 6)
            self.assertEqual(kwargs["substring_min_other_chars"], 3)
            self.assertFalse(kwargs["run_source_consistency_check"])
            self.assertFalse(kwargs["run_target_consistency_check"])
        finally:
            window.close()

    def test_invalid_remembered_options_keep_defaults_without_blocking_startup(self) -> None:
        config_path = self.config_dir / "workflow_options.json"
        for payload in (
            "{invalid",
            json.dumps({"version": 1, "options": {"checks": [False]}}),
            json.dumps({"version": 1, "options": {"input": {"start_row": 10**30}}}),
            json.dumps({"version": 1, "options": {"settings": {"term": {"mark_book": "false"}}}}),
        ):
            with self.subTest(payload=payload):
                config_path.write_text(payload, encoding="utf-8")
                window = self.make_app()
                try:
                    workflow = window.tool_frames["workflow"]
                    self.assertEqual(workflow.input_picker.path(), "")
                    self.assertEqual(workflow.start_row.value(), 2)
                    self.assertTrue(workflow.term_check.isChecked())
                    self.assertFalse(workflow.target_consistency_check.isChecked())
                    self.assertTrue(workflow.mark_book.isChecked())
                    self.assertIn("已使用默认设置", workflow.status.text())
                finally:
                    window.close()

    def test_remember_options_write_failure_preserves_previous_saved_choices(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            workflow.remember_options_button.click()
            saved = workflow.options_store.config_path.read_bytes()
            workflow.set_all_tasks(False)
            with (
                patch("tools.workflow.gui_options.os.replace", side_effect=OSError("无法写入")),
                patch("tools.workflow.qt_page.show_error") as error,
            ):
                workflow.remember_options_button.click()
            error.assert_called_once_with(workflow, "记住选项失败", "无法写入")
            self.assertEqual(workflow.options_store.config_path.read_bytes(), saved)
            self.assertFalse(workflow.options_store.config_path.with_suffix(".json.tmp").exists())
        finally:
            window.close()

    def test_workflow_runs_excel_processing_through_background_worker(self) -> None:
        window = self.make_app()
        try:
            workflow = window.tool_frames["workflow"]
            workflow.input_picker.set_path(r"C:\input\sample.xlsx")
            workflow.sheet.addItem("Sheet1")
            workflow.source_column.setText("A")
            workflow.target_column.setText("B")
            workflow.run_in_background = Mock()

            workflow.run_selected_tasks()

            workflow.run_in_background.assert_called_once()
            call_kwargs = workflow.run_in_background.call_args.kwargs
            self.assertEqual(call_kwargs["kwargs"]["input_file"], r"C:\input\sample.xlsx")
            self.assertEqual(call_kwargs["kwargs"]["sheet"], "Sheet1")
            self.assertTrue(call_kwargs["kwargs"]["run_term_pair_check"])
            self.assertTrue(call_kwargs["kwargs"]["run_target_text_check"])
            self.assertTrue(call_kwargs["kwargs"]["run_source_consistency_check"])
            self.assertFalse(call_kwargs["kwargs"]["run_target_consistency_check"])
            self.assertTrue(call_kwargs["kwargs"]["run_number_check"])
            self.assertTrue(call_kwargs["kwargs"]["run_url_check"])
            self.assertEqual(call_kwargs["kwargs"]["term_mark_styles"], ("【】", "[]"))
            self.assertEqual(
                call_kwargs["kwargs"]["tag_token_types"],
                ("angle", "square_color", "brace", "newline", "pipe"),
            )
            self.assertFalse(call_kwargs["kwargs"]["tag_check_order"])
            workflow.tag_check_order.setChecked(True)
            workflow.run_selected_tasks()
            self.assertTrue(workflow.run_in_background.call_args.kwargs["kwargs"]["tag_check_order"])
            workflow.pipe_tag.setChecked(False)
            workflow.run_selected_tasks()
            self.assertNotIn("pipe", workflow.run_in_background.call_args.kwargs["kwargs"]["tag_token_types"])
            workflow.set_all_tasks(False)
            workflow.run_in_background.reset_mock()
            workflow.run_selected_tasks()
            workflow.run_in_background.assert_called_once()
            options = workflow.run_in_background.call_args.kwargs["kwargs"]
            self.assertFalse(any(value for key, value in options.items() if key.startswith("run_")))
        finally:
            window.close()

    def test_batch_worker_uses_values_captured_on_gui_thread(self) -> None:
        window = self.make_app()
        try:
            batcher = window.tool_frames["excel_batcher"]
            batcher.split_input.set_path(r"C:\input\sample.xlsx")
            batcher.split_sheet.addItem("Sheet1")
            batcher.batch_size.setValue(250)
            batcher.header_rows.setValue(2)
            batcher.split_output.set_path(r"C:\output\batches")
            batcher.run_in_background = Mock()

            batcher.run_split()
            task = batcher.run_in_background.call_args.args[0]

            batcher.split_sheet.setCurrentText("")
            batcher.batch_size.setValue(999)
            batcher.header_rows.setValue(0)
            batcher.split_output.clear()
            with patch("tools.excel_batcher.qt_page.split_workbook", return_value=Mock()) as split:
                task()

            split.assert_called_once_with(
                input_file=r"C:\input\sample.xlsx",
                sheet="Sheet1",
                batch_size=250,
                header_rows=2,
                output_dir=r"C:\output\batches",
            )
        finally:
            window.close()

    def test_window_refuses_to_close_while_background_task_is_running(self) -> None:
        window = self.make_app()
        workflow = window.tool_frames["workflow"]
        worker = Mock()
        workflow._workers.add(worker)
        event = QCloseEvent()
        try:
            with patch("toolshub_gui.show_warning") as warning:
                window.closeEvent(event)

            self.assertFalse(event.isAccepted())
            warning.assert_called_once()
            self.assertIn("一键质量检查", warning.call_args.args[2])
        finally:
            workflow._workers.clear()
            window.close()

    def test_window_refuses_to_close_with_worker_in_hidden_sync_tab(self) -> None:
        window = self.make_app()
        sync = window.tool_frames["content_sync"]
        try:
            for running_index in (0, 1):
                with self.subTest(running_tab=running_index):
                    page = sync.tabs.widget(running_index)
                    page._workers.add(Mock())
                    sync.tabs.setCurrentIndex(1 - running_index)
                    event = QCloseEvent()
                    try:
                        with patch("toolshub_gui.show_warning") as warning:
                            window.closeEvent(event)
                        self.assertFalse(event.isAccepted())
                        warning.assert_called_once()
                        self.assertIn("内容同步", warning.call_args.args[2])
                    finally:
                        page._workers.clear()
            self.assertFalse(sync.has_running_tasks())
        finally:
            window.close()

    def test_qa_workflow_argument_accepts_finder_excel_path(self) -> None:
        args = build_argument_parser().parse_args(["--qa-workflow", "/tmp/QA input.xlsx"])
        self.assertEqual(args.qa_workflow, "/tmp/QA input.xlsx")

    def test_nbsp_restore_argument_accepts_finder_excel_path(self) -> None:
        args = build_argument_parser().parse_args(["--nbsp-restore", "/tmp/French input.xlsx"])
        self.assertEqual(args.nbsp_restore, "/tmp/French input.xlsx")

    def test_gui_instance_lock_rejects_a_second_instance(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            lock_path = str(Path(tmp_dir) / "gui.lock")
            first_lock = _acquire_gui_instance_lock(lock_path)
            try:
                self.assertIsNotNone(first_lock)
                self.assertIsNone(_acquire_gui_instance_lock(lock_path))
            finally:
                if first_lock is not None:
                    first_lock.unlock()

    def test_nbsp_finder_action_loads_safe_defaults_and_schedules_restore(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            workbook_path = Path(tmp_dir) / "French input.xlsx"
            workbook_path.touch()
            window = self.make_app()
            try:
                restorer = window.tool_frames["french_nbsp"]
                self.assertIsInstance(restorer, FrenchNbspPage)
                restorer.load_input_file = Mock()
                restorer.run_restore = Mock()
                window._bring_window_to_front = Mock()
                with patch("toolshub_gui.QTimer.singleShot", side_effect=lambda _delay, callback: callback()):
                    window.open_french_nbsp_restore_file(str(workbook_path))
                restorer.load_input_file.assert_called_once_with(
                    str(workbook_path.absolute()),
                    reset_options=True,
                )
                restorer.run_restore.assert_called_once_with()
                window._bring_window_to_front.assert_called_once_with()
            finally:
                window.close()


if __name__ == "__main__":
    unittest.main()
