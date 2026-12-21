"""ExcelMerge 审查第二轮验收（REVIEW recheck @29ac74a，2026-12-21）。

离屏运行，只操作临时工作簿，不访问激活服务。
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

sys.path.insert(0, str(Path.cwd()))
os.environ["QT_QPA_PLATFORM"] = "offscreen"
try:
    from . import test_review_regressions as prior
except ImportError:  # unittest discover -s tests (顶层模块名)
    import test_review_regressions as prior
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
from openpyxl.utils.datetime import CALENDAR_MAC_1904, to_excel
from PySide6.QtCore import QItemSelectionModel
from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox
from src.core.comparator import ExcelComparator as Comparator
from src.core.excel_loader import ExcelLoader as Loader
from src.core.merger import ExcelMerger as Merger

book = prior.book
data = prior.data


def cached_book(path, wb, entries):
    """写入真实 OOXML 工作表的公式结果缓存，随后用 openpyxl 验证输入。"""
    raw = path.with_suffix(".base.xlsx")
    wb.save(raw)
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with ZipFile(raw) as source, ZipFile(path, "w") as output:
        for entry in source.infolist():
            content = source.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(content)
                for coord, (value, kind) in entries.items():
                    cell = root.find(f".//{ns}c[@r='{coord}']")
                    assert cell.find(ns+"f") is not None
                    cell.set("t", kind)
                    cell.find(ns+"v").text = str(value)
                content = ET.tostring(root, encoding="utf-8")
            output.writestr(entry, content)
    return str(path)


class Core(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.target = self.root / "target.xlsx"

    def saved(self, wb, cached=None):
        Loader.save_workbook(wb, str(self.target), cached)
        return load_workbook(self.target)

    def test_validation_rejected_before_commit(self):
        """校验阶段拒绝提交时，原件完整且没有临时残留。"""
        book([["safe"]]).save(self.target)
        before = self.target.read_bytes()
        wb=book([["edited"]])
        def corrupt(path):
            Path(path).write_bytes(b"not an xlsx")
        with patch.object(wb,"save",side_effect=corrupt):
            with self.assertRaises(ValueError):
                Loader.save_workbook(wb,str(self.target))
        self.assertTrue(before == self.target.read_bytes())
        self.assertEqual(list(self.root.iterdir()), [self.target])

    def test_replace_fails_before_commit(self):
        """最终替换失败时，带缓存和特殊字符的原件保持不变。"""
        prior.with_cached_result(self.target, '="A&B"', 'A&B', 'str', 'R&D')
        wb = load_workbook(self.target)
        cached = load_workbook(self.target, data_only=True)
        wb.active["B1"] = "new"
        before = self.target.read_bytes()
        with patch("src.core.excel_loader.os.replace", side_effect=PermissionError("locked")):
            with self.assertRaises(PermissionError):
                self.saved(wb, cached)
        self.assertTrue(before == self.target.read_bytes())
        self.assertEqual(list(self.root.glob(".excelmerge_*")), [])

    def test_symlink_mode(self):
        """保存到符号链接应保留链接和目标文件权限。"""
        book([["before"]]).save(self.target)
        self.target.chmod(0o640)
        link = self.root / "reference link.xlsx"
        link.symlink_to(self.target.name)
        Loader.save_workbook(book([["after"]]), str(link))
        self.assertTrue(link.is_symlink())
        self.assertEqual(self.target.stat().st_mode & 0o777, 0o640)
        self.assertEqual(load_workbook(self.target).active["A1"].value, "after")

    def test_text_bool_and_error_cache(self):
        """同一工作簿内文本、布尔、错误和数字的缓存往返。"""
        source = self.root / "types.xlsx"
        wb = book([['="A<&B"', '=1=1', '=1/0', '="00123"', '=3*4']], 'R&D')
        cached_book(source, wb, {"A1": ("A<&B", "str"), "B1": (1, "b"), "C1": ("#DIV/0!", "e"),
                                 "D1": ("00123", "str"), "E1": (12, "n")})
        cached = load_workbook(source, data_only=True)
        self.saved(load_workbook(source), cached)
        current = load_workbook(self.target, data_only=True)
        cells = lambda w: [(c.value, c.data_type) for c in w.active[1]]
        self.assertEqual(cells(current), cells(cached))

    def test_cached_date_1904(self):
        """使用 1904 日期系统的工作簿，写回缓存不能变更日期。"""
        from datetime import datetime
        source = self.root / "dates.xlsx"
        wb = book([["=DATE(2024,1,1)"]])
        wb.epoch = CALENDAR_MAC_1904
        wb.active["A1"].number_format = "yyyy-mm-dd"
        day = datetime(2024, 1, 1)
        cached_book(source, wb, {"A1": (to_excel(day, wb.epoch), "n")})
        cache = load_workbook(source, data_only=True)
        self.assertEqual(cache.active["A1"].value, day)
        self.saved(load_workbook(source), cache)
        self.assertEqual(load_workbook(self.target, data_only=True).active["A1"].value, day)

    def test_real_error_is_not_text(self):
        """复制 #N/A 错误应保留错误类型，不能变成普通文本。"""
        source, target = data([["#N/A"]]), data([["old"]])
        self.assertEqual(source.worksheet["A1"].data_type, "e")
        Merger.copy_single_cell(source, 0, 0, target, 0)
        cell = self.saved(target.worksheet.parent).active["A1"]
        self.assertEqual((cell.value, cell.data_type), ("#N/A", "e"))

    def test_literal_formula_distinction(self):
        """相同字符串分别作公式及文本，应能发现语义差异。"""
        src = book([["result"], ["=1+1"]])
        src.active["A2"].data_type = "s"
        other = book([["result"], ["=1+1"]])
        result = Comparator.compare_sheets(Loader.extract_sheet_data(src.active),
                                           Loader.extract_sheet_data(other.active))
        self.assertTrue(result.has_differences(), result.stats)

    def test_key_duplicates(self):
        """主键重复时按出现顺序配对，独占行也只出现一次。"""
        l = data([["ID", "v"], [1, "a"], [1, "b"], [2, "c"]])
        r = data([["ID", "v"], [1, "a"], [9, "x"], [1, "b"], [2, "c"]])
        diff = Comparator.compare_sheets(l, r, key_cols=[0])
        self.assertEqual([(p.left_row,p.right_row) for p in diff.aligned_rows],
                         [(0,0),(1,1),(None,2),(2,3),(3,4)])

    def test_reorder_with_added_column(self):
        """列重排并新增一列，工作簿中仍应只有一列 Price 和一列 Qty。"""
        left = data([["ID","Price","Qty"], [1,10,2]])
        right = data([["ID","Qty","Price","Note"], [1,2,15,"new"]])
        diff = Comparator.compare_sheets(left, right)
        Merger.merge_right_to_left(diff, left, right)
        rows = list(self.saved(left.worksheet.parent).active.values)
        self.assertEqual(len(rows[0]), 4, rows)
        self.assertEqual(dict(zip(*rows)), {"ID":1,"Qty":2,"Price":15,"Note":"new"})

    def test_reordered_formula_reference(self):
        """列重排后目标公式不能把自身作为输入。"""
        left = data([["ID","Total","Price","Qty"], [1,0,10,2]])
        right = data([["ID","Price","Qty","Total"], [1,10,2,"=B2*C2"]])
        diff = Comparator.compare_sheets(left, right)
        self.assertEqual(diff.aligned_cols[1].right_col, 3)
        Merger.merge_right_to_left(diff, left, right)
        ws = self.saved(left.worksheet.parent).active
        self.assertNotIn("B2", str(ws["B2"].value), list(ws.values))

    def test_reorder_with_inserted_merged_row(self):
        """不同列序下新增含合并区域的行，合并范围也要使用列映射。"""
        left = data([["ID","D","A","B"], [1,"d","a","b"]])
        src = book([["ID","A","B","D"], [1,"a","b","d"], [2,"joined",None,"keep"]])
        src.active.merge_cells("B3:C3")
        right = Loader.extract_sheet_data(src.active)
        diff = Comparator.compare_sheets(left,right,key_cols=[0])
        self.assertEqual([cp.right_col for cp in diff.aligned_cols],[0,3,1,2])
        Merger.merge_right_to_left(diff,left,right)
        ws = self.saved(left.worksheet.parent).active
        self.assertEqual((str(ws.merged_cells), list(ws.values)[2]),
                         ("C3:D3", (2,"keep","joined",None)))

    def test_insert_column_in_merged_range(self):
        """合并区中间插入空列应按列扩展合并区。"""
        dst = book([["banner",None],["A","C"]])
        dst.active.merge_cells("A1:B1")
        Merger.insert_column_to_other(data([[None],["B"]]), 0, Loader.extract_sheet_data(dst.active), 1, 2)
        ws = self.saved(dst).active
        self.assertEqual((str(ws.merged_cells),list(ws.values)[1]),("A1:C1",("A","B","C")))

    def test_plain_column_insert_keeps_neighbors(self):
        """在合并区左边插列，右边普通单元格必须保留。"""
        wb = book([["ID","banner","keep"],[1,None,"safe"]])
        wb.active.merge_cells("B1:B2")
        Merger.insert_column_to_other(data([["New"],["value"]]),0,Loader.extract_sheet_data(wb.active),1,2)
        ws = self.saved(wb).active
        self.assertEqual((str(ws.merged_cells),ws["D2"].value), ("C1:C2","safe"))

    @staticmethod
    def rich():
        wb = book([["ID","Value"],[1,7]])
        ws = wb.active
        ws.add_table(Table(displayName="Prices", ref="A1:B2"))
        ws.conditional_formatting.add("B2",CellIsRule(operator="greaterThan",formula=["0"],
                                       fill=PatternFill(patternType="solid",fgColor="FF0000")))
        ws.print_area="A1:B2"
        return wb

    def test_full_file_extended(self):
        """整文件替换后仍有 Excel 表、条件格式与打印区域。"""
        original=self.rich()
        ws=self.saved(Merger.clone_workbook(original)).active
        self.assertEqual((list(ws.tables),len(ws.conditional_formatting),str(ws.print_area)),
                         (["Prices"],1,str(original.active.print_area)))

    def test_full_sheet_extended(self):
        """同名整表覆盖后仍有 Excel 表、条件格式与打印区域。"""
        original=self.rich()
        dst=book([["old"]])
        Merger.replace_sheet_in_workbook(Loader.extract_sheet_data(original.active),dst)
        ws=self.saved(dst).active
        self.assertEqual((list(ws.tables),len(ws.conditional_formatting),str(ws.print_area)),
                         (["Prices"],1,str(original.active.print_area)))

    def test_image_source_still_saveable(self):
        """整文件替换不能消耗源工作簿的已加载图片，源文件之后还需能保存。"""
        from openpyxl.drawing.image import Image
        if not Path("ExcelMerge.png").is_file():
            self.skipTest("需项目自带 ExcelMerge.png")
        try:
            import PIL
        except ImportError:
            self.skipTest("需 Pillow")
        wb=book([["source"]])
        wb.active.add_image(Image("ExcelMerge.png"),"C3")
        path=self.root/"image.xlsx"
        wb.save(path)
        src=load_workbook(path)
        Merger.clone_workbook(src)
        src.active["A1"]="edited"
        try:
            saved=self.saved(src)
        except Exception as exc:
            self.fail(f"整文件替换后源工作簿再保存失败 {exc!r}")
        self.assertEqual(len(saved.active._images),1)


class Gui(unittest.TestCase):
    """复用上一轮离屏窗口和临时目录的准备、等待及清理函数。"""
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    setUp = prior.Window.setUp
    close_window = prior.Window.close_window
    wait = prior.Window.wait
    create = prior.Window.create
    pair = prior.Window.pair
    copy_right_cell = prior.Window.copy_right_cell
    save = prior.Window.save

    def open_books(self, left, right):
        for side,wb in (("left",left),("right",right)):
            path = self.root / f"{side}.xlsx"
            wb.save(path)
            self.w.load_file(side,str(path))
            self.wait()

    def select_from_right(self, coords, action):
        table = self.w.right_table
        table.clearSelection()
        self.w._ctx_table = table
        for r,c in coords:
            table.selectionModel().select(table.model().index(r,c),QItemSelectionModel.Select)
        action()
        self.wait()

    def test_delete_only_row_cache(self):
        """只删一行，移上来的公式不能使用同一坐标的旧常量作结果。"""
        self.w.key_cols=[0]
        left = book([["ID","result"],[1,99],[2,"=2+3"]])
        right = book([["ID","result"],[2,"=2+3"]])
        a=cached_book(self.root/"l.xlsx",left,{"B3":(5,"n")})
        b=cached_book(self.root/"r.xlsx",right,{"B2":(5,"n")})
        self.assertEqual(load_workbook(a,data_only=True).active["B3"].value,5)
        self.w.load_file("left",a)
        self.wait()
        self.w.load_file("right",b)
        self.wait()
        self.assertEqual(self.w.diff_result.aligned_rows[1].status,"left_only")
        self.select_from_right([(1,0)],self.w._ctx_copy_row)
        self.save()
        wb=load_workbook(a)
        self.assertEqual(wb.active["B2"].value,"=2+3")
        result=load_workbook(a,data_only=True).active["B2"].value
        self.assertIn(result,(None,5),f"cache={result}, fullCalcOnLoad={wb.calculation.fullCalcOnLoad}")

    def test_delete_only_column_cache(self):
        """只删一列，左移的公式不能使用同一坐标旧常量。"""
        left=book([["ID","old","result"],[1,99,"=2+3"]])
        right=book([["ID","result"],[1,"=2+3"]])
        a=cached_book(self.root/"l.xlsx",left,{"C2":(5,"n")})
        b=cached_book(self.root/"r.xlsx",right,{"B2":(5,"n")})
        self.w.load_file("left",a)
        self.wait()
        self.w.load_file("right",b)
        self.wait()
        self.assertEqual(self.w.diff_result.aligned_cols[1].status,"left_only")
        self.select_from_right([(0,1)],self.w._ctx_copy_column)
        self.save()
        wb=load_workbook(a)
        self.assertEqual(wb.active["B2"].value,"=2+3")
        result=load_workbook(a,data_only=True).active["B2"].value
        self.assertIn(result,(None,5),f"cache={result}, fullCalcOnLoad={wb.calculation.fullCalcOnLoad}")

    def test_cache_missing_not_different_result(self):
        """同一公式只在一边缺缓存，不能在保存后凭空产生公式结果差异。"""
        for side, note in (("left","old"),("right","new")):
            wb=book([["ID","result","note"],[1,"=2+3",note]])
            path=cached_book(self.root/f"{side}.xlsx",wb,{"B2":(5,"n")})
            self.w.load_file(side,path)
            self.wait()
        self.copy_right_cell(1,2)
        self.assertFalse(self.w.diff_result.has_differences())
        self.save()
        self.assertEqual(list(self.w.left_wb.active.values),list(self.w.right_wb.active.values))
        self.assertFalse(self.w.diff_result.has_differences(), self.w.diff_result.diff_cell_set)

    def switch_dirty(self, choice, expected):
        left=book([["ID","name"],[1,"old"]])
        right=book([["ID","name"],[1,"new"]])
        for wb in (left,right):
            wb.create_sheet("Other")["A1"]="Other"
        self.open_books(left,right)
        self.copy_right_cell(1,1)
        with patch.object(QMessageBox,"question",return_value=choice):
            self.w.left_sheet_combo.setCurrentText("Other")
            self.wait()
        self.assertEqual(load_workbook(self.w.left_path)["Data"]["B2"].value,expected)
        self.assertEqual((self.w.left_sheet_name,self.w.left_sheet_combo.currentText(),
                          self.w.right_sheet_name),("Other","Other","Data"))

    def test_save_and_switch(self):
        """有修改时从单侧下拉菜单切表，选择保存后应完成切换。"""
        self.switch_dirty(QMessageBox.Save,"new")

    def test_discard_and_switch(self):
        """有修改时从单侧下拉菜单切表，选择不保存后应完成切换。"""
        self.switch_dirty(QMessageBox.Discard,"old")

    def test_cancel_file_switch_external(self):
        """在外部合并模式取消覆盖打开，应保留输出绑定与修改。"""
        output=self.create("merged", [["ID","v"],[1,0]])
        self.w.load_merge_files(self.create("local",[["ID","v"],[1,1]]),
                                self.create("remote",[["ID","v"],[1,2]]), output)
        self.wait()
        self.copy_right_cell(1,1)
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Cancel):
            self.w.load_file("left", self.create("other", [["other"]]))
            self.wait()
        self.save()
        self.assertEqual(load_workbook(output).active["B2"].value,2)

    def test_swap_external_with_backup(self):
        """外部合并时左右互换，备份与输出仍应跟随被修改的工作簿。"""
        self.w._backup_enabled=True
        files=[self.create(n,[["ID","v"],[1,i]]) for i,n in enumerate(("out","local","remote"))]
        self.w.load_merge_files(files[1],files[2],files[0])
        self.wait()
        self.copy_right_cell(1,1)
        self.w.swap_sides()
        self.wait()
        self.save("保存右侧")
        self.assertEqual([load_workbook(p).active["B2"].value for p in files],[2,1,2])
        self.assertEqual([load_workbook(p).active["B2"].value for p in self.root.glob("out_backup_*.xlsx")],[0])

    def test_external_change_other_input(self):
        """左侧已有待写回的外部合并结果，换右侧参考文件不能悄悄改写左输入。"""
        files=[self.create(n,[["ID","v"],[1,i]]) for i,n in enumerate(("out","local","remote","extra"))]
        self.w.load_merge_files(files[1],files[2],files[0])
        self.wait()
        self.copy_right_cell(1,1)
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Save):
            self.w.load_file("right",files[3])
            self.wait()
            self.save()
        self.assertEqual([load_workbook(p).active["B2"].value for p in files],[2,1,2,3])

    def test_cancelled_close_after_failed_save(self):
        """退出时模拟文件占用，必须拦截退出并保留修改。"""
        from PySide6.QtGui import QCloseEvent
        self.pair([["ID","v"],[1,"a"]],[["ID","v"],[1,"b"]])
        self.copy_right_cell(1,1)
        event=QCloseEvent()
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Save), \
             patch.object(Loader,"save_workbook",side_effect=PermissionError("locked")):
            self.w.closeEvent(event)
        self.assertFalse(event.isAccepted())
        self.assertTrue(self.w._dirty["left"])
        self.assertEqual(load_workbook(self.w.left_path).active["B2"].value,"a")

    def test_three_alternating_saves(self):
        """先保存全部，再保存左侧，再保存全部，三个修改均落盘。"""
        self.pair([["ID","A","B","C"],[1,1,2,3]],[["ID","A","B","C"],[1,11,22,33]])
        for col,choice in enumerate(("保存全部","保存左侧","保存全部"),1):
            self.copy_right_cell(1,col)
            self.save(choice)
            self.assertIs(self.w.left_sheet_data.worksheet.parent,self.w.left_wb)
        self.assertEqual(list(load_workbook(self.w.left_path).active.values)[1],(1,11,22,33))

    def test_partial_row_failure_visible(self):
        """多行复制在第二行失败，要么回滚，要么如实标记并显示部分修改。"""
        self.pair([["ID","v"],[1,"a"],[2,"b"]],[["ID","v"],[1,"A"],[2,"B"]])
        real=Merger.copy_row_to_other
        def fault(source,src_i,*args,**kwargs):
            if src_i==2:
                raise ValueError("simulated failure at row 3")
            return real(source,src_i,*args,**kwargs)
        with patch.object(Merger,"copy_row_to_other",side_effect=fault):
            self.select_from_right([(1,0),(2,0)],self.w._ctx_copy_row)
        state=(self.w.left_wb.active["B2"].value,self.w.left_table.item(1,1).text(),self.w._dirty["left"])
        self.assertIn(state,[("a","a",False),("A","A",True)])

    def test_next_column_twice(self):
        """两个非相邻的独占列，连续两次下一差异应能到达两列。"""
        self.pair([["ID","name"],[1,"Alice"]],[["ID","qty","name","price"],[1,2,"Alice",30]])
        moves=[]
        for _ in range(2):
            self.w.next_diff()
            moves.append(self.w.right_table.currentColumn())
        self.assertEqual(moves,[1,3])

    def test_invalid_sheet_name(self):
        """改名被工作簿拒绝时，标签和下拉都要恢复。"""
        self.pair([["abc"]],[["abc"]])
        with patch.object(QInputDialog,"getText",return_value=("Bad/Name",True)):
            self.w.bottom_bar._on_tab_double_clicked("Data")
        self.assertEqual((self.w.left_wb.sheetnames,self.w.bottom_bar.get_sheet_names(),
                          self.w.left_sheet_combo.currentText()),(["Data"],["Data"],"Data"))

    def test_rename_sheet_formula(self):
        """表名改变不应留下引用不存在工作表的公式。"""
        left,right=book([[10]]),book([[10]])
        for wb in (left,right):
            wb.create_sheet("Summary")["A1"]="=Data!A1"
        self.open_books(left,right)
        with patch.object(QInputDialog,"getText",return_value=("Prices",True)):
            self.w.bottom_bar._on_tab_double_clicked("Data")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("Prices",wb.sheetnames)
        self.assertIn("Prices",wb["Summary"]["A1"].value)

    def test_mixed_columns(self):
        """在右侧选中一个仅右和一个仅左列，整列操作后保留共有列。"""
        self.pair([["ID","Name","Cost","Old"],[1,"Alice",10,"remove"]],
                  [["ID","Extra","Name","Cost","Tag"],[1,"new","Alice",10,"new2"]])
        coords=[(0,i) for i,pair in enumerate(self.w.diff_result.aligned_cols) if pair.status!="same"]
        self.select_from_right(coords,self.w._ctx_copy_column)
        self.save()
        self.assertEqual(list(load_workbook(self.w.left_path).active.values),list(self.w.right_wb.active.values))


if __name__=="__main__":
    unittest.main()
