import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

from openpyxl import Workbook
from openpyxl.utils import column_index_from_string

import config
import config_form9
from controllers.base_controller import BaseController
from services.excel_utils import list_template_files, list_templates
from services.form9_engine import Form9Engine
from services.sf10_engine import SF10Engine


def _set_cell(ws, row, column, value):
    ws.cell(row=row, column=column_index_from_string(column), value=value)


def _make_sf10_workbook(path, students, grade11, include_optional_terms=True):
    workbook = Workbook()
    master = workbook.active
    master.title = "MASTER SHEET"
    for offset, student in enumerate(students):
        row = config.MASTER_START_ROW + offset
        if grade11:
            _set_cell(master, row, "B", student["name"])
            _set_cell(master, row, "C", student["lrn"])
            _set_cell(master, row, "G", "Section 11")
        else:
            values = {
                "name": student["name"],
                "lrn": student["lrn"],
                "sex": student["sex"],
                "age": 18,
                "section": "Section 12",
                "last": student["last"],
                "first": student["first"],
                "middle": "",
                "school_year": "2026-2027",
            }
            for key, column in config.MASTER_COLS.items():
                _set_cell(master, row, column, values.get(key))

    if grade11:
        for sheet_config in config.G11_SHEETS.values():
            ws = workbook.create_sheet(sheet_config["name"])
            for offset, student in enumerate(students):
                row = config.G11_START_ROW + offset
                _set_cell(ws, row, "A", student["lrn"])
                _set_cell(ws, row, "B", student["grade_name"])
                for source, _ in sheet_config["pairs"]:
                    _set_cell(ws, row, source, student["grade"])
    else:
        for sheet_name, sheet_config in config.G12_SHEETS.items():
            if not include_optional_terms and sheet_name in config.OPTIONAL_G12_SHEETS:
                continue
            ws = workbook.create_sheet(sheet_name)
            for offset, student in enumerate(students):
                row = config.G12_START_ROW + offset
                _set_cell(ws, row, "A", student["lrn"])
                _set_cell(ws, row, "B", student["grade_name"])
                for source, _ in sheet_config["map"]:
                    _set_cell(ws, row, source, student["grade"] + 10)
    workbook.save(path)


def _make_form9_workbook(path, student, grade11, include_optional_terms=True):
    workbook = Workbook()
    master = workbook.active
    master.title = "MASTER SHEET"
    row = config_form9.MASTER_START_ROW
    if grade11:
        _set_cell(master, row, "B", student["name"])
        _set_cell(master, row, "C", student["lrn"])
        for sheet_config in config_form9.G11_SHEETS.values():
            ws = workbook.create_sheet(sheet_config["name"])
            grade_row = sheet_config["start_row"]
            _set_cell(ws, grade_row, "A", student["lrn"])
            _set_cell(ws, grade_row, "B", student["grade_name"])
            for source, _ in sheet_config["map"]:
                _set_cell(ws, grade_row, source, student["grade"])
    else:
        values = {
            "name": student["name"],
            "lrn": student["lrn"],
            "sex": student["sex"],
            "last_school": "Previous School",
            "school_year": "2026-2027",
        }
        for key, column in config_form9.MASTER_COLS.items():
            _set_cell(master, row, column, values.get(key))
        for sheet_name, sheet_config in config_form9.G12_SHEETS.items():
            if not include_optional_terms and sheet_name in config_form9.OPTIONAL_G12_SHEETS:
                continue
            ws = workbook.create_sheet(sheet_name)
            grade_row = sheet_config["start_row"]
            _set_cell(ws, grade_row, "A", student["lrn"])
            _set_cell(ws, grade_row, "B", student["grade_name"])
            for source, _ in sheet_config["map"]:
                _set_cell(ws, grade_row, source, student["grade"] + 10)
    workbook.save(path)


class FolderProcessingTests(unittest.TestCase):
    def test_scans_more_than_1000_students_across_multiple_files(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            g11_folder = os.path.join(temp_dir, "grade11")
            g12_folder = os.path.join(temp_dir, "grade12")
            os.makedirs(g11_folder)
            os.makedirs(g12_folder)
            template = os.path.join(temp_dir, config.TEMPLATE_NAME)
            Workbook().save(template)

            students = [
                {
                    "lrn": f"{number:012}",
                    "name": f"Student {number}",
                    "grade_name": f"Conso Row {number}",
                    "last": f"Last{number}",
                    "first": f"First{number}",
                    "sex": "MALE",
                    "grade": 80 + number % 10,
                }
                for number in range(1, 1002)
            ]
            for batch, start in enumerate(range(0, len(students), 400), 1):
                group = students[start:start + 400]
                _make_sf10_workbook(
                    os.path.join(g11_folder, f"g11_{batch}.xlsx"), group, True
                )
                _make_sf10_workbook(
                    os.path.join(g12_folder, f"g12_{batch}.xlsx"),
                    group,
                    False,
                    include_optional_terms=False,
                )

            with patch("services.sf10_engine.TemplatePatcher") as patcher:
                patcher.return_value.build_bytes.return_value = b"sf10"
                engine = SF10Engine(g11_folder, g12_folder, template, lambda *_: None)
                engine.run()

            self.assertEqual(engine.stats["processed"], 1001)
            self.assertEqual(engine.stats["success"], 1001)
            self.assertEqual(engine.stats["missing"], 0)
            self.assertEqual(engine.stats["failed"], 0)
            self.assertEqual(len(engine.results), 1001)

    def test_form9_matches_records_from_multiple_workbooks_by_lrn(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            g11_folder = os.path.join(temp_dir, "grade11")
            g12_folder = os.path.join(temp_dir, "grade12")
            os.makedirs(g11_folder)
            os.makedirs(g12_folder)
            template = os.path.join(temp_dir, config_form9.TEMPLATE_NAME)
            Workbook().save(template)
            students = [
                {
                    "lrn": "000000000101",
                    "name": "Student One",
                    "sex": "MALE",
                    "grade_name": "Different Grade Row Name",
                    "grade": 81,
                },
                {
                    "lrn": "000000000102",
                    "name": "Student Two",
                    "sex": "FEMALE",
                    "grade_name": "Another Grade Row Name",
                    "grade": 92,
                },
            ]
            for index, student in enumerate(students, 1):
                _make_form9_workbook(
                    os.path.join(g11_folder, f"g11_{index}.xlsx"), student, True
                )
                _make_form9_workbook(
                    os.path.join(g12_folder, f"g12_{index}.xlsx"),
                    student,
                    False,
                    include_optional_terms=False,
                )

            with patch("services.form9_engine.SingleSheetPatcher") as patcher:
                patcher.return_value.build_bytes.return_value = b"form9"
                engine = Form9Engine(g11_folder, g12_folder, template, lambda *_: None)
                engine.run()

            self.assertEqual(engine.stats["processed"], 2)
            self.assertEqual(engine.stats["success"], 2)
            self.assertEqual(engine.stats["missing"], 0)
            self.assertEqual(engine.stats["failed"], 0)
            self.assertEqual(len(engine.results), 2)
            output_folder = os.path.join(temp_dir, config_form9.OUTPUT_FOLDER_NAME)
            with patch("services.form9_engine._recalculate_workbooks"):
                self.assertEqual(engine.save_to(output_folder), 2)
            self.assertEqual(
                set(os.listdir(output_folder)),
                {"MALE", "FEMALE", "processing_log.txt"},
            )
            self.assertEqual(len(os.listdir(os.path.join(output_folder, "MALE"))), 1)
            self.assertEqual(len(os.listdir(os.path.join(output_folder, "FEMALE"))), 1)

    def test_template_choices_only_include_matching_templates(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            filenames = (
                config.TEMPLATE_NAME,
                "Copy of GAS_SHS_TEMPLATE_SF10.xlsx",
                "GAS SF10 for 26-27.xlsx",
                config_form9.TEMPLATE_NAME,
            )
            for filename in filenames:
                Workbook().save(os.path.join(temp_dir, filename))

            choices = list_templates(
                temp_dir, config.TEMPLATE_NAME, ("SHS", "TEMPLATE", "SF10")
            )

            self.assertEqual(
                {os.path.basename(path) for path in choices},
                {config.TEMPLATE_NAME, "Copy of GAS_SHS_TEMPLATE_SF10.xlsx"},
            )
            form9_choices = list_templates(
                temp_dir,
                config_form9.TEMPLATE_NAME,
                config_form9.TEMPLATE_KEYWORDS,
            )
            self.assertEqual(
                {os.path.basename(path) for path in form9_choices},
                {config_form9.TEMPLATE_NAME},
            )

    def test_choose_template_folder_refreshes_template_dropdown(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            filenames = ("Alternate Layout.xlsx", "Custom Form 2027.xlsm")
            for filename in filenames:
                with open(os.path.join(temp_dir, filename), "wb") as template_file:
                    template_file.write(b"template")
            with open(os.path.join(temp_dir, "~$locked.xlsx"), "wb") as temporary_file:
                temporary_file.write(b"temporary")
            with open(os.path.join(temp_dir, "notes.csv"), "wb") as unrelated_file:
                unrelated_file.write(b"not an Excel template")

            controller = BaseController.__new__(BaseController)
            controller.template_name = config.TEMPLATE_NAME
            controller.template_keywords = ("SHS", "TEMPLATE", "SF10")
            controller.template_label = "SF10 Template"
            controller.template_dir = ""
            controller.template_files = []
            controller.template_options = []
            controller.template_path = MagicMock()
            controller.template_choice = MagicMock()
            controller.view = MagicMock()

            with patch(
                "controllers.base_controller.filedialog.askdirectory",
                return_value=temp_dir,
            ):
                controller.pick_template_folder()

            self.assertEqual(controller.template_dir, temp_dir)
            self.assertEqual(controller.template_options, list(filenames))
            self.assertEqual(
                {os.path.basename(path) for path in list_template_files(temp_dir)},
                set(filenames),
            )
            controller.template_path.set.assert_called_once_with(
                os.path.join(temp_dir, filenames[0])
            )
            controller.template_choice.set.assert_called_once_with(filenames[0])
            controller.view.refresh_template_options.assert_called_once_with()


if __name__ == "__main__":
    unittest.main()
