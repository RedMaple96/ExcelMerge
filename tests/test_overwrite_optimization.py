"""双向覆盖批量优化与公式语义比较的常驻回归。"""
from __future__ import annotations

import unittest
from itertools import permutations
from unittest.mock import patch

from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

try:  # unittest discover -s tests
    from .test_review_round3 import book, sheet
except ImportError:  # pragma: no cover
    from test_review_round3 import book, sheet

from src.core.comparator import ExcelComparator as C
from src.core.merger import ExcelMerger as M

VALUES = {"Amount": 20, "Qty": 2}


def rows(cols, formula):
    return [["ID", *cols, "Result"], [1, *(VALUES[x] for x in cols), formula]]


def compare(formulas):
    return C.compare_sheets(sheet(formulas[0]), sheet(formulas[1]), key_cols=[0])


class OverwriteBatch(unittest.TestCase):
    def tail(self, n):
        a = book([["ID", "A", "B", "C"]] + [[i, i, i, i] for i in range(n)])
        b = book([["ID", "A", "B", "C"]] + [[i, i, i, i] for i in range(n * 2)])
        return a, b

    def test_tail_fast_path_does_not_insert_per_row(self):
        a, b = self.tail(40)
        da, db = sheet(a), sheet(b)
        diff = C.compare_sheets(da, db, key_cols=[0])
        with patch.object(M, "insert_row_to_other", wraps=M.insert_row_to_other) as ins:
            M.merge_right_to_left(diff, da, db)
        self.assertEqual(ins.call_count, 0)
        self.assertEqual([list(r) for r in da.worksheet.values],
                         [list(r) for r in db.worksheet.values])

    def test_tail_fast_path_left_direction(self):
        base, extended = self.tail(30)
        da, db = sheet(extended), sheet(base)  # left extended, right base
        diff = C.compare_sheets(da, db, key_cols=[0])
        with patch.object(M, "insert_row_to_other", wraps=M.insert_row_to_other) as ins:
            M.merge_left_to_right(diff, da, db)
        self.assertEqual(ins.call_count, 0)
        self.assertEqual([list(r) for r in db.worksheet.values],
                         [list(r) for r in da.worksheet.values])

    def test_middle_blocks_are_grouped(self):
        a = book([["ID", "v"], [0, 0], [5, 5]])
        b = book([["ID", "v"]] + [[i, i] for i in range(6)])
        da, db = sheet(a), sheet(b)
        diff = C.compare_sheets(da, db, key_cols=[0])
        with patch.object(M, "insert_row_to_other", wraps=M.insert_row_to_other) as ins:
            M.merge_right_to_left(diff, da, db)
        self.assertEqual(ins.call_count, 0)
        self.assertEqual([list(r) for r in da.worksheet.values],
                         [list(r) for r in db.worksheet.values])

    def test_metadata_scenario_falls_back_to_row_insert(self):
        a = book([["ID", "v"], [0, 0], [5, 5]])
        dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
        a.active.add_data_validation(dv)
        dv.add("B2:B3")
        b = book([["ID", "v"]] + [[i, i] for i in range(6)])
        da, db = sheet(a), sheet(b)
        diff = C.compare_sheets(da, db, key_cols=[0])
        with patch.object(M, "insert_row_to_other", wraps=M.insert_row_to_other) as ins:
            M.merge_right_to_left(diff, da, db)
        self.assertGreater(ins.call_count, 0)
        self.assertEqual([list(r) for r in da.worksheet.values],
                         [list(r) for r in db.worksheet.values])


class FormulaEquivalence(unittest.TestCase):
    def flagged(self, left_formula, right_formula, *, left_cols=("Amount", "Qty"),
                right_cols=("Qty", "Amount")):
        a = sheet(book(rows(left_cols, left_formula)))
        b = sheet(book(rows(right_cols, right_formula)))
        diff = C.compare_sheets(a, b, key_cols=[0])
        return (1, 3) in diff.diff_cell_set, diff

    def test_reordered_equivalent(self):
        flagged, d = self.flagged("=B2/C2", "=C2/B2")
        self.assertFalse(flagged)
        self.assertTrue(d.has_differences() is False)

    def test_same_text_different_reference_still_different(self):
        flagged, _ = self.flagged("=B2/C2", "=B2/C2")
        self.assertTrue(flagged)

    def test_absolute_marker_difference_not_cleared(self):
        flagged, _ = self.flagged("=$B2/C2", "=C2/B2")
        self.assertTrue(flagged)

    def test_formula_vs_constant_not_cleared(self):
        flagged, _ = self.flagged("=B2/C2", "=10")
        self.assertTrue(flagged)

    def test_string_literal_inside_formula_preserved(self):
        flagged, _ = self.flagged('=B2/C2&"B2/C2"', '=C2/B2&"B2/C2"')
        self.assertFalse(flagged)

    def test_range_reference_equivalent(self):
        flagged, _ = self.flagged("=SUM(B2:B2)/SUM(C2:C2)",
                                  "=SUM(C2:C2)/SUM(B2:B2)")
        self.assertFalse(flagged)

    def test_row_reorder_equivalent(self):
        a = sheet(book([["ID", "Amount", "Qty", "Result"],
                        [1, 20, 2, "=B2/C2"], [2, 30, 5, "=B3/C3"]]))
        b = sheet(book([["ID", "Amount", "Qty", "Result"],
                        [2, 30, 5, "=B2/C2"], [1, 20, 2, "=B3/C3"]]))
        self.assertFalse(C.compare_sheets(a, b, key_cols=[0]).diff_cell_set)

    def test_other_diff_in_same_row_remains(self):
        a = sheet(book([["ID", "Amount", "Qty", "Result", "X"],
                        [1, 20, 2, "=B2/C2", 1]]))
        b = sheet(book([["ID", "Qty", "Amount", "Result", "X"],
                        [1, 2, 20, "=C2/B2", 2]]))
        d = C.compare_sheets(a, b, key_cols=[0])
        self.assertIn((1, 4), d.diff_cell_set)
        self.assertNotIn((1, 3), d.diff_cell_set)


class RatioMatrix216(unittest.TestCase):
    FIELDS = {"Amount": 20, "Qty": 2, "Rate": 5}

    @staticmethod
    def grid(cols, expr):
        return [["ID", *cols, "Price"],
                [1, *(RatioMatrix216.FIELDS[x] for x in cols), expr]]

    def test_full_permutation_matrix(self):
        import tempfile
        from pathlib import Path
        from openpyxl import load_workbook as load

        flags_before = {"equiv_perm": 0, "same_perm": 0}
        false_after = 0
        total = 0
        for mode in ("right", "left"):
            for sc in permutations(self.FIELDS):
                fa, fq = (chr(66 + sc.index(x)) for x in ("Amount", "Qty"))
                source = book(self.grid(sc, f"={fa}2/{fq}2"))
                for tc in permutations(self.FIELDS):
                    ta, tq = (chr(66 + tc.index(x)) for x in ("Amount", "Qty"))
                    for kind, old in (
                        ("zero", 0),
                        ("same-text", f"={fa}2/{fq}2"),
                        ("equivalent", f"={ta}2/{tq}2"),
                    ):
                        target = book(self.grid(tc, old))
                        if mode == "right":
                            before = C.compare_sheets(sheet(target), sheet(source), key_cols=[0])
                            d = C.compare_sheets(sheet(target), sheet(source), key_cols=[0])
                            M.merge_right_to_left(d, sheet(target), sheet(source))
                        else:
                            before = C.compare_sheets(sheet(source), sheet(target), key_cols=[0])
                            d = C.compare_sheets(sheet(source), sheet(target), key_cols=[0])
                            M.merge_left_to_right(d, sheet(source), sheet(target))
                        if kind == "equivalent" and sc != tc:
                            flags_before["equiv_perm"] += int(bool(before.diff_cell_set))
                        if kind == "same-text" and sc != tc:
                            flags_before["same_perm"] += int(bool(before.diff_cell_set))
                        with tempfile.TemporaryDirectory() as td:
                            p = Path(td) / "out.xlsx"
                            target.save(p)
                            reloaded = load(p).active
                            after = C.compare_sheets(sheet(target), sheet(load(p)), key_cols=[0])
                            false_after += int(bool(after.diff_cell_set))
                            correct = (
                                reloaded["E2"].data_type == "f"
                                and reloaded["E2"].value == f"={ta}2/{tq}2"
                                and reloaded[ta + "1"].value == "Amount"
                                and reloaded[tq + "1"].value == "Qty"
                            )
                            self.assertTrue(correct, (mode, sc, tc, kind, reloaded["E2"].value))
                            total += 1
        self.assertEqual(total, 216)
        self.assertEqual(flags_before["equiv_perm"], 0)
        self.assertEqual(flags_before["same_perm"], 60)
        self.assertEqual(false_after, 0)


if __name__ == "__main__":
    unittest.main()
