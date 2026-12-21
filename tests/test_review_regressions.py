"""ExcelMerge 审查回归（来自 REVIEW.zh-CN.md / d0a0470，2026-12-21）。

请在项目根目录运行：
  QT_QPA_PLATFORM=offscreen python3 -B -m unittest tests.test_review_regressions -v

断言表达期望行为。测试使用临时工作簿和离屏 Qt，不连接授权服务，不修改项目。
"""
from __future__ import annotations

import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path.cwd()))
os.environ["QT_QPA_PLATFORM"] = "offscreen"

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from PySide6.QtCore import QItemSelectionModel
from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
from src.core.comparator import ExcelComparator
from src.core.excel_loader import ExcelLoader
from src.core.merger import ExcelMerger
from src.gui.main_window import MainWindow


def book(rows, name="Data"):
    wb = Workbook()
    wb.active.title = name
    for row in rows:
        wb.active.append(row)
    return wb


def data(rows):
    return ExcelLoader.extract_sheet_data(book(rows).active)


def with_cached_result(path, formula, result, kind="n", sheet="Data", second=None):
    """创建带真实 OOXML 缓存值的测试输入。openpyxl 正常写入公式时会清空缓存。"""
    raw = path.with_suffix(".original.xlsx")
    book([[formula, second]], sheet).save(raw)
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with ZipFile(raw) as source, ZipFile(path, "w") as output:
        for item in source.infolist():
            content = source.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(content)
                cell = root.find(".//" + ns + "c[@r='A1']")
                cell.set("t", kind)
                cell.find(ns + "v").text = str(result)
                content = ET.tostring(root, encoding="utf-8")
            output.writestr(item, content)


class Files(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(prefix="excelmerge-review-")
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.output = self.root / "output.xlsx"

    def roundtrip_cache(self, formula, value, kind, sheet="Data"):
        source = self.root / "input.xlsx"
        with_cached_result(source, formula, value, kind, sheet)
        wb = ExcelLoader.load_workbook(str(source))
        cached = ExcelLoader.load_workbook_cached(str(source))
        self.assertEqual(cached.active["A1"].value, value)
        ExcelLoader.save_workbook(wb, str(self.output), cached)
        try:
            actual = load_workbook(self.output, data_only=True).active["A1"].value
        except Exception as exc:
            self.fail(f"保存后无法读取工作簿 {exc!r}")
        self.assertEqual(actual, value)
        self.assertIs(type(actual), type(value))

    def test_cache_xml_escape(self):
        """缓存文本中的 & 不得破坏工作簿 XML。"""
        self.roundtrip_cache('="A&B"', "A&B", "str")

    def test_cache_type(self):
        """文本公式的结果需要保留前导零及文本类型。"""
        self.roundtrip_cache('="00123"', "00123", "str")

    def test_sheet_name_escape(self):
        """含 & 的工作表名仍应匹配原缓存。"""
        self.roundtrip_cache("=3*5", 15, "n", "R&D")

    def test_failed_write_preserves_original(self):
        """模拟写入中断，目标应保持字节不变。"""
        wb = book([["original"]])
        wb.save(self.output)
        before = self.output.read_bytes()
        wb.active["A1"] = "edited"

        def interrupted(path, *args, **kwargs):
            Path(path).write_bytes(b"partial")
            raise OSError("simulated write error")

        with patch.object(wb, "save", side_effect=interrupted):
            with self.assertRaises(Exception):
                ExcelLoader.save_workbook(wb, str(self.output))
        self.assertTrue(self.output.read_bytes() == before, "保存失败，原工作簿已被截断")

    def test_formula_never_gets_old_constant_as_cache(self):
        """覆盖常量后，新公式没有缓存时不能继承常量的值。"""
        left = book([["ID", "value"], [1, 99], [2, "=1+1"]])
        left.save(self.output)
        cached = load_workbook(self.output, data_only=True)
        before = ExcelLoader.extract_sheet_data(left.active, cached.active)
        incoming = data([["ID", "value"], [1, "=2+3"], [2, "=1+1"]])
        ExcelMerger.copy_single_cell(incoming, 1, 1, before, 1)
        ExcelLoader.save_workbook(left, str(self.output), cached)
        self.assertEqual(load_workbook(self.output).active["B2"].value, "=2+3")
        value = load_workbook(self.output, data_only=True).active["B2"].value
        self.assertIn(value, (None, 5), "可不写缓存并启用重算，不可保留旧常量")

    def test_literal_equals(self):
        """等号开头的普通文本不应被改成公式。"""
        wb = book([["=1+1"]])
        wb.active["A1"].data_type = "s"
        wb.save(self.output)
        src = load_workbook(self.output)
        dst = book([["old"]])
        ExcelLoader.copy_cell_value(src.active["A1"], dst.active["A1"])
        dst.save(self.output)
        self.assertEqual(load_workbook(self.output).active["A1"].data_type, "s")

    def test_clone_preserves_sheet_features(self):
        """文件级替换应保留隐藏状态、批注、超链接和数据验证。"""
        wb = book([["item"], ["product"]])
        ws = wb.active
        ws["A2"].comment = Comment("note", "review")
        ws["A2"].hyperlink = "https://example.org/"
        dv = DataValidation(type="list", formula1='"product,other"')
        ws.add_data_validation(dv)
        dv.add("A2")
        wb.create_sheet("Internal").sheet_state = "hidden"
        wb.save(self.output)
        original = load_workbook(self.output)
        ExcelMerger.clone_workbook(original).save(self.output)
        saved = load_workbook(self.output)

        def features(w):
            sheet = w["Data"]
            return (w["Internal"].sheet_state, bool(sheet["A2"].comment),
                    bool(sheet["A2"].hyperlink), len(sheet.data_validations.dataValidation))

        self.assertEqual(features(saved), features(original))

    def test_merged_row_insert(self):
        """在合并区上方插行应保留其下方非合并数据。"""
        wb = book([["ID", "Name"], ["banner"], [1, "keep"]])
        wb.active.merge_cells("A2:B2")
        ExcelMerger.insert_row_to_other(
            data([[0, "new"]]), 0, ExcelLoader.extract_sheet_data(wb.active), 1, 2
        )
        wb.save(self.output)
        saved = load_workbook(self.output).active
        self.assertEqual((str(saved.merged_cells), saved["B4"].value), ("A3:B3", "keep"))

    def check_order(self, left_wins):
        dst = data([["ID"], [1], [4]])
        src = data([["ID"], [1], [2], [3], [4]])
        l, r = (src, dst) if left_wins else (dst, src)
        merge = ExcelMerger.merge_left_to_right if left_wins else ExcelMerger.merge_right_to_left
        merge(ExcelComparator.compare_sheets(l, r), l, r)
        self.assertEqual(list(dst.worksheet.values), list(src.worksheet.values))

    def test_insert_order_left_wins(self):
        """左覆盖应保留连续新增行的原始顺序。"""
        self.check_order(True)

    def test_insert_order_right_wins(self):
        """右覆盖应保留连续新增行的原始顺序。"""
        self.check_order(False)

    def test_reordered_insert(self):
        """左覆盖新增行须写入右侧同名的物理列。"""
        left = data([["ID", "Name", "Qty"], [1, "Alice", 4], [2, "Bob", 5]])
        right = data([["Qty", "Name", "ID"], [4, "Alice", 1]])
        ExcelMerger.merge_left_to_right(ExcelComparator.compare_sheets(left, right), left, right)
        self.assertEqual(list(right.worksheet.values)[2], (5, "Bob", 2))

    def test_key_row_order(self):
        """两侧公共键顺序一致时，不应把右侧末行插到前一个匹配键前。"""
        left = data([["ID"], [1], [2], [3]])
        right = data([["ID"], [1], [3], [4]])
        diff = ExcelComparator.compare_sheets(left, right, key_cols=[0])
        indices = [row.right_row for row in diff.aligned_rows if row.right_row is not None]
        self.assertEqual(indices, [0, 1, 2, 3])

    def test_reordered_header_repeated_values(self):
        """当列发生重排时，内容相同的数值行不应抢占表头。"""
        left = data([["ID", "Jan", "Feb"], [1, 0, 0], [2, 21, 22]])
        right = data([["ID", "Feb", "Jan"], [1, 0, 0], [2, 22, 21]])
        diff = ExcelComparator.compare_sheets(left, right)
        self.assertEqual([c.right_col for c in diff.aligned_cols], [0, 2, 1])
        self.assertFalse(diff.has_differences())

    def test_new_formula_inputs_invalidate_cache(self):
        """改变公式的输入后，同一坐标不应沿用旧结果。"""
        path = self.root / "start.xlsx"
        with_cached_result(path, "=B1*2", 2, second=1)
        wb = ExcelLoader.load_workbook(str(path))
        cached = ExcelLoader.load_workbook_cached(str(path))
        dst = ExcelLoader.extract_sheet_data(wb.active, cached.active)
        src = data([["=B1*2", 7]])
        ExcelMerger.copy_single_cell(src, 0, 1, dst, 0)
        ExcelLoader.save_workbook(wb, str(self.output), cached)
        actual = load_workbook(self.output, data_only=True).active["A1"].value
        self.assertIn(actual, (None, 14))


class Window(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        folder = tempfile.TemporaryDirectory(prefix="excelmerge-window-")
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.w = MainWindow()
        self.w._backup_enabled = False
        self.addCleanup(self.close_window)
        self.enterContext(patch.object(QMessageBox, "critical", return_value=QMessageBox.Ok))
        self.enterContext(patch.object(QMessageBox, "warning", return_value=QMessageBox.Ok))

    def close_window(self):
        self.w._dirty.update(left=False, right=False)
        self.w.close()
        self.app.processEvents()

    def wait(self):
        deadline = time.monotonic() + 8
        while time.monotonic() < deadline:
            self.app.processEvents()
            if all(getattr(self.w, key) is None for key in
                   ("_compare_worker", "_sheet_summary_worker", "_load_worker",
                    "_save_worker", "_reload_worker")):
                self.app.processEvents()
                return
            time.sleep(0.002)
        self.fail("工作线程未在 8 秒内完成")

    def create(self, name, rows):
        path = self.root / (name + ".xlsx")
        book(rows).save(path)
        return str(path)

    def pair(self, left, right=None):
        self.w.load_file("left", self.create("left", left))
        self.wait()
        if right is not None:
            self.w.load_file("right", self.create("right", right))
            self.wait()

    def copy_right_cell(self, row, col):
        self.w._ctx_table = self.w.right_table
        self.w.right_table.setCurrentCell(row, col)
        self.w._ctx_row, self.w._ctx_col = row, col
        self.w._ctx_copy_single_cell()
        self.wait()

    def save(self, choice="保存全部"):
        with patch.object(QInputDialog, "getItem", return_value=(choice, True)):
            self.w.save()
        self.wait()

    def two_saves(self, choice):
        self.pair([["ID", "A", "B"], [1, 10, 20]], [["ID", "A", "B"], [1, 11, 22]])
        self.copy_right_cell(1, 1)
        self.save(choice)
        self.assertEqual(list(load_workbook(self.w.left_path).active.values)[1], (1, 11, 20))
        self.copy_right_cell(1, 2)
        self.assertEqual(self.w.left_table.item(1, 2).text(), "22")
        self.save(choice)
        self.assertFalse(self.w._dirty["left"])
        self.assertEqual(list(load_workbook(self.w.left_path).active.values)[1], (1, 11, 22))

    def test_two_saves_all(self):
        """同一张表连续修改两次，每次保存全部，第二次必须写入磁盘。"""
        self.two_saves("保存全部")

    def test_two_saves_async(self):
        """单侧后台保存后，第二次修改也必须写入磁盘。"""
        self.two_saves("保存左侧")

    def test_reordered_cell(self):
        """右侧实际 A 列的 Name 应写入左侧 B 列，不应覆盖 ID。"""
        self.pair([["ID", "Name"], [1, "old"]], [["Name", "ID"], ["new", 1]])
        self.assertEqual(self.w.diff_result.aligned_cols[1].right_col, 0)
        self.copy_right_cell(1, 1)
        self.save()
        self.assertEqual(list(load_workbook(self.w.left_path).active.values)[1], (1, "new"))

    def test_failed_save_blocks_file_change(self):
        """换文件时选保存，保存遇到异常应保留原窗口、路径和未保存内容。"""
        self.pair([["ID", "Name"], [1, "old"]], [["ID", "Name"], [1, "new"]])
        self.copy_right_cell(1, 1)
        next_file = self.create("next", [["other"]])
        with patch.object(QMessageBox, "question", return_value=QMessageBox.Save), \
             patch.object(ExcelLoader, "save_workbook", side_effect=PermissionError("locked")):
            self.w.load_file("left", next_file)
            self.wait()
        self.assertEqual((Path(self.w.left_path).name, self.w.left_wb.active["B2"].value,
                          self.w._dirty["left"]), ("left.xlsx", "new", True))

    def test_one_side_save(self):
        """只有左侧加载时，保存全部应跳过右侧。"""
        self.pair([["only"]])
        try:
            self.save()
        except TypeError as exc:
            self.fail(f"单侧保存抛出异常 {exc}")

    def test_external_target_released(self):
        """外部合并完成后手动打开新文件，原输出路径不能再被写入。"""
        merged = self.create("merged", [["ID", "value"], [1, 0]])
        self.w.load_merge_files(self.create("local", [["ID", "value"], [1, 1]]),
                                self.create("remote", [["ID", "value"], [1, 2]]), merged)
        self.wait()
        self.copy_right_cell(1, 1)
        self.save()
        self.assertEqual(load_workbook(merged).active["B2"].value, 2)
        self.w.load_file("left", self.create("other", [["ID", "value"], [1, 3]]))
        self.wait()
        self.w.load_file("right", self.create("another", [["ID", "value"], [1, 4]]))
        self.wait()
        self.copy_right_cell(1, 1)
        self.save()
        self.assertEqual((load_workbook(merged).active["B2"].value,
                          load_workbook(self.root / "other.xlsx").active["B2"].value), (2, 4))

    def test_whole_file_cache_source(self):
        """右侧整文件替换左侧，不应把左侧旧缓存写进新文件。"""
        for side, val in (("left", 4), ("right", 8)):
            path = self.root / f"{side}.xlsx"
            with_cached_result(path, f"={val // 2}*2", val)
            self.w.load_file(side, str(path))
            self.wait()
        with patch.object(QMessageBox, "question", return_value=QMessageBox.Yes):
            self.w._replace_whole_file("right")
        self.wait()
        self.save()
        self.assertEqual(load_workbook(self.w.left_path).active["A1"].value, "=4*2")
        self.assertEqual(load_workbook(self.w.left_path, data_only=True).active["A1"].value, 8)

    def test_uncached_formula_visible(self):
        """公式没有缓存时，需显示公式本身。"""
        self.pair([["price"], ["=3*4"]], [["price"], [12]])
        self.assertEqual(self.w.left_table.item(1, 0).text(), "=3*4")

    def test_renamed_tab(self):
        """点击重命名后的标签应传递新表名。"""
        self.pair([["abc"]], [["abc"]])
        bar = self.w.bottom_bar
        with patch.object(QInputDialog, "getText", return_value=("Renamed", True)):
            bar._on_tab_double_clicked("Data")
        self.save()
        self.assertIn("Renamed", self.w.left_wb.sheetnames)
        bar._tabs["Renamed"].click()
        self.wait()
        self.assertEqual((self.w.left_sheet_name, self.w.right_sheet_name), ("Renamed", "Renamed"))

    def test_mixed_row_changes(self):
        """主键匹配后同时选择新增和删除，不能用插入前的下标删除。"""
        self.w.key_cols = [0]
        self.pair([["ID"], [1], [3], [4]], [["ID"], [1], [2], [3]])
        table = self.w.right_table
        self.w._ctx_table = table
        for i, pair in enumerate(self.w.diff_result.aligned_rows):
            if pair.status in ("left_only", "right_only"):
                table.selectionModel().select(table.model().index(i, 0), QItemSelectionModel.Select)
        self.w._ctx_copy_row()
        self.wait()
        self.assertEqual(list(self.w.left_wb.active.values), list(self.w.right_wb.active.values))

    def test_column_only_view(self):
        """仅有新增列时，差异导航不应提示无差异，差异视图应可见。"""
        self.pair([["ID"], [1]], [["ID", "Name"], [1, "Alice"]])
        self.assertTrue(self.w.diff_result.has_differences())
        self.w.filter_combo.setCurrentIndex(1)
        self.w.next_diff()
        report = (self.w.diff_label.text(), self.w.status_label.text(),
                  self.w.right_table.isRowHidden(1))
        self.assertTrue(report[1] != "无差异" and not report[2], report)

    def test_summary_after_settings(self):
        """修改忽略列后，应刷新所有表的差异标记。"""
        from PySide6.QtCore import QTimer
        for side, val in (("left", 1), ("right", 2)):
            rows = [["ID", "value"], [1, val]]
            wb = book(rows)
            ws = wb.create_sheet("Other")
            for row in rows:
                ws.append(row)
            path = str(self.root / (side + ".xlsx"))
            wb.save(path)
            self.w.load_file(side, path)
            self.wait()
        self.assertEqual(self.w._sheet_diff_summary, {"Data": True, "Other": True})

        def accept():
            dlg = self.app.activeModalWidget()
            dlg._ignore_checks[1].setChecked(True)
            dlg._on_accept()

        QTimer.singleShot(50, accept)
        self.w.open_column_settings()
        self.wait()
        self.assertEqual(self.w._sheet_diff_summary, {"Data": False, "Other": False})

    def test_old_workbooks_released(self):
        """连续打开不同工作表名的文件，失效的缓存不能持续持有全部旧工作簿。"""
        import gc
        import weakref
        refs = []
        for i in range(12):
            path = str(self.root / f"f{i}.xlsx")
            book([["value"]], f"S{i}").save(path)
            self.w.load_file("left", path)
            self.wait()
            refs.append(weakref.ref(self.w.left_wb))
        gc.collect()
        self.assertEqual(sum(ref() is not None for ref in refs), 1)

    def test_cross_sheet_summary(self):
        """跨表写入后，被改的表与其对侧同名表需要重比。"""
        for side in ("left", "right"):
            wb = book([["ID", "Amount"], [1, 10]])
            other = wb.create_sheet("Other")
            other.append(["ID", "Amount"])
            other.append([1, 20])
            path = str(self.root / f"{side}.xlsx")
            wb.save(path)
            self.w.load_file(side, path)
            self.wait()
        self.w.right_sheet_combo.setCurrentText("Other")
        self.wait()
        self.copy_right_cell(1, 1)
        self.assertEqual(self.w.left_wb["Data"]["B2"].value, 20)
        self.assertEqual(self.w.right_wb["Data"]["B2"].value, 10)
        self.assertTrue(self.w._sheet_diff_summary["Data"], self.w._sheet_diff_summary)

    def test_control_sync_scroll(self):
        """对照用例。等行高和列宽时双侧滚动条应同步。"""
        rows = [list(range(24)) for _ in range(60)]
        self.w.resize(1000, 600)
        self.w.show()
        self.pair(rows, rows)
        self.app.processEvents()
        for getter in ("verticalScrollBar", "horizontalScrollBar"):
            left = getattr(self.w.left_table, getter)()
            right = getattr(self.w.right_table, getter)()
            self.assertGreater(min(left.maximum(), right.maximum()), 80)
            left.setValue(47)
            self.assertEqual(right.value(), 47)
            right.setValue(80)
            self.assertEqual(left.value(), 80)

    def test_control_drop_two_files(self):
        """对照用例。模拟向主窗口投递两个文件，确认顺序及差异。"""
        from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
        from PySide6.QtGui import QDropEvent
        paths = [self.create(name, [["ID"], [i]]) for i, name in enumerate(("first", "second"))]
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(p) for p in paths])
        event = QDropEvent(QPointF(5, 5), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
        self.w.dropEvent(event)
        self.wait()
        self.assertTrue(event.isAccepted())
        self.assertEqual([self.w.left_path, self.w.right_path], paths)
        self.assertEqual(self.w.diff_result.stats["different"], 1)

    def test_control_one_save(self):
        """对照用例。同列顺序的首次复制、保存和重读。"""
        self.pair([["ID", "Name"], [1, "old"]], [["ID", "Name"], [1, "new"]])
        self.copy_right_cell(1, 1)
        self.save()
        self.assertEqual(list(load_workbook(self.w.left_path).active.values)[1], (1, "new"))
        self.assertFalse(self.w._dirty["left"])


if __name__ == "__main__":
    unittest.main()
