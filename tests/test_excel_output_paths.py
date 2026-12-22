from __future__ import annotations

import gc
import unittest
import weakref
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from openpyxl.styles import NamedStyle

from tools.excel_output import (
    find_last_value_row,
    load_workbook_for_editing,
    write_output_table,
)

from tools.chinese_target_checker.check_chinese_target import (
    build_default_output_path as build_chinese_target_output_path,
)
from tools.french_nbsp_restorer.restore_french_nbsp import (
    build_default_output_path as build_french_nbsp_output_path,
)
from tools.tag_placeholder_checker.check_tags_and_placeholders import (
    build_default_output_path as build_tag_check_output_path,
)
from tools.term_pair_checker.extract_terms_from_excel import (
    build_default_output_path as build_term_pair_output_path,
)
from tools.workflow.workflow_runner import (
    build_default_output_path as build_workflow_output_path,
)


class ExcelOutputPathTests(unittest.TestCase):
    def test_hyperlink_style_does_not_retain_closed_report(self) -> None:
        def make_report(custom_style):
            workbook = Workbook()
            try:
                workbook.active.title = "Data"
                if custom_style:
                    workbook.add_named_style(NamedStyle(name="Hyperlink", number_format="0.00"))
                sheet = write_output_table(
                    workbook, current_sheet_name="Data", sheet_name="Review",
                    headers=("行号",), rows=((2,), (3,)), row_link_target_column="B",
                )
                self.assertEqual(sheet["A2"].style, "Hyperlink")
                self.assertEqual(sheet["A3"].hyperlink.location, "'Data'!B3")
                if custom_style:
                    self.assertEqual(sheet["A2"].number_format, "0.00")
                return weakref.ref(workbook)
            finally:
                workbook.close()

        for custom_style in (False, True):
            with self.subTest(custom_style=custom_style):
                report = make_report(custom_style)
                gc.collect()
                self.assertIsNone(report())

    def test_find_last_value_row_uses_only_selected_columns_with_values(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet["A2"] = "source"
        worksheet["B5"] = False
        worksheet["Z1000"] = "unrelated tail"
        worksheet["A1001"].number_format = "@"

        self.assertEqual(
            find_last_value_row(worksheet, ("A", "B"), start_row=2),
            5,
        )
        self.assertEqual(
            find_last_value_row(worksheet, ("C", "D"), start_row=2),
            1,
        )

    def test_default_output_paths_put_tool_prefix_before_original_name(self) -> None:
        input_path = Path("/tmp/project/source.xlsx")

        cases = (
            (build_workflow_output_path, "workflow_check_source.xlsx"),
            (build_term_pair_output_path, "term_pair_check_source.xlsx"),
            (build_tag_check_output_path, "tag_check_source.xlsx"),
            (build_chinese_target_output_path, "target_chinese_check_source.xlsx"),
            (build_french_nbsp_output_path, "french_nbsp_restore_source.xlsx"),
        )

        for build_output_path, expected_name in cases:
            with self.subTest(expected_name=expected_name):
                self.assertEqual(build_output_path(input_path), input_path.with_name(expected_name))

    def test_default_output_paths_keep_excel_extension(self) -> None:
        input_path = Path("/tmp/project/source.xlsm")

        self.assertEqual(
            build_tag_check_output_path(input_path),
            input_path.with_name("tag_check_source.xlsm"),
        )

    def test_editable_workbook_loader_preserves_vba_for_xlsm_only(self) -> None:
        with patch("tools.excel_output.load_workbook") as load_workbook_mock:
            load_workbook_for_editing(Path("macro.xlsm"))
            load_workbook_mock.assert_called_once_with(
                Path("macro.xlsm"),
                keep_vba=True,
            )

        with patch("tools.excel_output.load_workbook") as load_workbook_mock:
            load_workbook_for_editing(Path("plain.xlsx"))
            load_workbook_mock.assert_called_once_with(
                Path("plain.xlsx"),
                keep_vba=False,
            )

    def test_unformatted_output_table_keeps_values_without_transient_formatting(self) -> None:
        workbook = Workbook()
        workbook.active.title = "Data"

        worksheet = write_output_table(
            workbook,
            current_sheet_name="Data",
            sheet_name="Temporary problems",
            headers=("行号", "问题描述"),
            rows=((2, "problem"),),
            row_link_target_column="B",
            format_output=False,
        )

        self.assertEqual(
            tuple(worksheet.values),
            (("行号", "问题描述"), (2, "problem")),
        )
        self.assertIsNone(worksheet.freeze_panes)
        self.assertIsNone(worksheet["A2"].hyperlink)
        self.assertEqual(worksheet["A2"].style_id, 0)


if __name__ == "__main__":
    unittest.main()
