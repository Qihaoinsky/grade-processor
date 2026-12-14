"""Smoke/regression tests using synthetic Excel data only."""
import ast
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock

from openpyxl import Workbook, load_workbook


def load_handler():
    path = Path(__file__).resolve().parents[1] / "grade_processor_v2.2.py"
    # Load the real handlers without creating the Tk window or entering mainloop.
    tree = ast.parse(path.read_bytes(), filename=str(path))
    tree.body = [node for node in tree.body if isinstance(
        node, (ast.Import, ast.ImportFrom, ast.FunctionDef))]
    namespace = {}
    exec(compile(tree, str(path), "exec"), namespace)
    return namespace


class GradeProcessorTests(unittest.TestCase):
    def run_fixture(self, mode):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "虚构成绩.xlsx"
            book = Workbook()
            book.active.title = "不处理"
            book.active["A1"] = "语文"
            sheet = book.create_sheet("虚构成绩")
            book.active = sheet
            sheet.append(["数学", "总分", "总分等地"])
            values = [100, 99, 98, 98, *range(96, 93, -1), 93, 93,
                      *range(91, 80, -1)]
            self.assertEqual(len(values), 20)
            for score in values:
                sheet.append([score, score * 2, "旧值"])
            sheet.append(["缺考", "缺考", "旧值"])
            sheet.append([None, None, "旧值"])
            book.save(path)
            original = path.read_bytes()

            module = load_handler()
            gui = Mock()
            module["grade_mode_combo"] = SimpleNamespace(get=lambda: mode)
            module["filedialog"] = SimpleNamespace(askopenfilename=lambda **_: str(path))
            module["messagebox"] = gui
            module["process_file"]()
            gui.showerror.assert_not_called()
            gui.showinfo.assert_called_once()
            self.assertEqual(path.read_bytes(), original)

            out = load_workbook(path.with_name("处理结果_" + path.name))
            self.assertIsNone(out["不处理"]["B1"].value)
            self.assertEqual(out.active["D1"].value, "数学等地")
            self.assertIsNone(out.active["C22"].value)
            self.assertIsNone(out.active["D23"].value)
            return [out.active.cell(r, 4).value for r in range(2, 22)]

    def test_junior_grades_and_ties(self):
        grades = self.run_fixture("初一、初二 (A:35%)")
        self.assertEqual(grades, ["A"] * 7 + ["B"] * 5 + ["C"] * 6 + ["D"] * 2)

    def test_senior_grades_and_ties(self):
        grades = self.run_fixture("初三 (A+:15%)")
        self.assertEqual(grades, ["A+"] * 4 + ["A"] * 3 + ["B"] * 5 + ["C"] * 6 + ["D"] * 2)


if __name__ == "__main__":
    unittest.main()

