"""ExcelMerge 第三轮独立验收。与 recheck.py、review_regressions.py 放在一起。
在项目根目录执行 python3 -B /path/to/round3.py -v。仅使用合成数据。
"""
from __future__ import annotations

import gc
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from unittest.mock import patch
import weakref

sys.path.insert(0, str(Path.cwd()))
os.environ["QT_QPA_PLATFORM"] = "offscreen"
try:
    from . import test_review_recheck as p
except ImportError:  # unittest discover -s tests
    import test_review_recheck as p
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from PySide6.QtCore import QCoreApplication, QEvent
from PySide6.QtWidgets import QInputDialog, QMessageBox, QFileDialog

book, data, C, M, L = p.book, p.data, p.Comparator, p.Merger, p.Loader


def sheet(obj):
    if isinstance(obj, list):
        obj = book(obj)
    return L.extract_sheet_data(obj.active)


def merge(dst, src, mode="right"):
    dst, src = sheet(dst), sheet(src)
    if mode == "left":
        diff = C.compare_sheets(src, dst, key_cols=[0])
        M.merge_left_to_right(diff, src, dst)
    else:
        diff = C.compare_sheets(dst, src, key_cols=[0])
        if mode == "append":
            M.append_rows(diff, dst, src, key_cols=[0])
        else:
            M.merge_right_to_left(diff, dst, src)
    return dst.worksheet.parent


def image_book(root):
    from openpyxl.drawing.image import Image
    try:
        import PIL
    except ImportError:
        raise unittest.SkipTest("需要 Pillow")
    icon = Path("ExcelMerge.png")
    if not icon.is_file():
        raise unittest.SkipTest("需要项目的 ExcelMerge.png")
    src = book([["image"]])
    src.active.add_image(Image(str(icon)), "C3")
    path = root/"source-png.xlsx"
    src.save(path)
    return load_workbook(path)


class Core(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix="round3-core-")
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root/"result.xlsx"

    def save_read(self, wb):
        L.save_workbook(wb, str(self.path))
        return load_workbook(self.path).active

    def test_simple_reorder(self):
        """对照。列重排后检查完整公式及类型，避免只断言未自引用。"""
        dst = [["ID","Total","Price","Qty"], [1,0,10,2]]
        src = [["ID","Price","Qty","Total"], [1,10,2,"=B2*C2"]]
        cell = self.save_read(merge(dst, src))["B2"]
        self.assertEqual((cell.value,cell.data_type), ("=C2*D2","f"))

    def test_absolute_and_string(self):
        """对照。移动相对和绝对引用，保留公式内的字符串常量。"""
        dst = [["ID","Total","Price","Qty"], [1,0,10,2]]
        src = [["ID","Price","Qty","Total"], [1,10,2,'=IF($B$2>0,B2*C$2,"B2")']]
        cell = self.save_read(merge(dst, src))["B2"]
        self.assertEqual(cell.value,'=IF($C$2>0,C2*D$2,"B2")')

    def test_formula_insert_id(self):
        """右覆盖插入中间 ID，旧记录的公式应引用最终所在行。"""
        dst = [["ID","Price","Total"],[1,10,0],[3,30,0]]
        src = [["ID","Price","Total"],[1,10,0],[2,20,"=B3*2"],[3,30,"=B4*2"]]
        ws = self.save_read(merge(dst, src))
        self.assertEqual((ws["A4"].value,ws["C4"].value), (3,"=B4*2"), list(ws.values))

    def test_formula_insert_field(self):
        """右覆盖插入中间列。公式应指向 Price，不应读取 New。"""
        dst = [["ID","Price","Total"],[1,10,0]]
        src = [["ID","New","Price","Total"],[1,50,10,"=C2*2"]]
        ws = self.save_read(merge(dst,src))
        self.assertEqual((ws["C1"].value,ws["D2"].value), ("Price","=C2*2"),list(ws.values))

    def test_formula_insert_field_reverse(self):
        """左覆盖插入中间列。检查反方向的目标字段及公式。"""
        dst = [["ID","Price","Total"],[1,10,0]]
        src = [["ID","New","Price","Total"],[1,50,10,"=C2*2"]]
        ws = self.save_read(merge(dst,src,"left"))
        self.assertEqual((ws["C1"].value,ws["D2"].value), ("Price","=C2*2"),list(ws.values))

    def test_formula_new_row_reordered(self):
        """新增行也要按目标列序改写公式，避免自引用。"""
        dst = [["ID","Total","Price","Qty"],[1,0,10,2]]
        src = [["ID","Price","Qty","Total"],[1,10,2,0],[2,20,3,"=B3*C3"]]
        ws = self.save_read(merge(dst,src))
        self.assertEqual(ws["B3"].value,"=C3*D3",list(ws.values))

    def test_formula_append(self):
        """追加模式把中间行移到末尾。公式必须随数据移到目标行。"""
        dst = [["ID","Price","Total"],[1,10,0],[3,30,0]]
        src = [["ID","Price","Total"],[1,10,0],[2,20,"=B3*2"],[3,30,0]]
        ws = self.save_read(merge(dst,src,"append"))
        self.assertEqual((ws["A4"].value, ws["C4"].value), (2,"=B4*2"),list(ws.values))

    def test_delete_row_ref(self):
        """删除上方数据行时，移动的公式不能引用原有行号。"""
        dst = sheet([["ID","Price","Total"],[1,10,0],[2,20,"=B3*2"]])
        M.delete_row(dst,1)
        ws = self.save_read(dst.worksheet.parent)
        self.assertEqual((ws["A2"].value,ws["C2"].value), (2,"=B2*2"),list(ws.values))

    def test_noncontiguous_sum(self):
        """SUM 的两列输入被总计列分开，不可把公式自身纳入计算。"""
        dst = [["ID","A","Total","B"],[1,10,0,2]]
        src = [["ID","A","B","Total"],[1,10,2,"=SUM(B2:C2)"]]
        ws = self.save_read(merge(dst,src))
        self.assertIn(ws["C2"].value, ("=SUM(B2,D2)","=B2+D2","=SUM(D2,B2)","=D2+B2"),list(ws.values))

    def test_lowercase_refs(self):
        """Excel 合法的小写单元格引用也应映射。"""
        dst = [["ID","Total","Price","Qty"], [1,0,10,2]]
        src = [["ID","Price","Qty","Total"], [1,10,2,"=b2*c2"]]
        cell = self.save_read(merge(dst,src))["B2"]
        self.assertEqual(cell.value.upper(), "=C2*D2")

    def test_literal_equals_overwrite(self):
        """右覆盖时，普通等号文本在磁盘上仍是文本。"""
        src=book([["ID","Text"],[1,"=1+1"]])
        src.active["B2"].data_type="s"
        src.save(self.root/"literal.xlsx")
        src=load_workbook(self.root/"literal.xlsx")
        self.assertEqual(src.active["B2"].data_type,"s")
        ws=self.save_read(merge([["ID","Text"],[1,"old"]],src))
        self.assertEqual((ws["B2"].value,ws["B2"].data_type),("=1+1","s"))

    def test_literal_equals_left(self):
        """左覆盖重排列时，普通文本的内容和类型均须保留。"""
        src=book([["ID","A","Text"],[1,10,"=B2"]])
        src.active["C2"].data_type="s"
        ws=self.save_read(merge([["ID","Text","A"],[1,"old",10]],src,"left"))
        self.assertEqual((ws["B2"].value,ws["B2"].data_type),("=B2","s"))

    def test_merged_column_by_key(self):
        """ID 调序加新增列，纵向合并区应跟随映射后的行并保留非合并值。"""
        dst=[["ID","A"],[3,"c"],[1,"a"],[2,"b"]]
        src=book([["ID","Extra","A"],[1,"joined","a"],[2,None,"b"],[3,"keep","c"]])
        src.active.merge_cells("B2:B3")
        ws=self.save_read(merge(dst,src))
        self.assertEqual((str(ws.merged_cells),ws["B2"].value,ws["B3"].value),
                         ("B3:B4","keep","joined"),list(ws.values))

    def test_merged_row_not_contiguous(self):
        """对照。横向合并映射不连续时至少不覆盖中间无关数据。"""
        dst=[["ID","A","D","B"],[1,"a","d","b"]]
        src=book([["ID","A","B","D"],[1,"a","b","d"],[2,"joined",None,"keep"]])
        src.active.merge_cells("B3:C3")
        ws=self.save_read(merge(dst,src))
        self.assertEqual(list(ws.values)[2],(2,"joined","keep",None))

    def test_table_style_preserved(self):
        """源表含 Excel 表样式。整表替换后需保留表样式和行条纹。"""
        src = book([["ID","v"],[1,3]])
        t = Table(displayName="Prices",ref="A1:B2")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9",showRowStripes=True)
        src.active.add_table(t)
        src.save(self.root/"styled.xlsx")
        src=load_workbook(self.root/"styled.xlsx")
        target=book([["before"]])
        M.replace_sheet_in_workbook(sheet(src),target)
        ws=self.save_read(target)
        self.assertIn("Prices",ws.tables)
        style=ws.tables["Prices"].tableStyleInfo
        self.assertEqual((getattr(style,"name",None),getattr(style,"showRowStripes",None)),
                         ("TableStyleMedium9",True))

    def test_image_retry_replace(self):
        """图片文件保存时最终替换失败，解除占用后应能用内存对象重试。"""
        wb=image_book(self.root)
        wb.active["A1"]="pending"
        book([["before"]]).save(self.path)
        before=self.path.read_bytes()
        with patch("src.core.excel_loader.os.replace",side_effect=PermissionError("locked")):
            with self.assertRaises(PermissionError):
                self.save_read(wb)
        self.assertTrue(self.path.read_bytes()==before)
        try:
            ws=self.save_read(wb)
        except Exception as e:
            self.fail(f"重试失败 {e!r}")
        self.assertEqual((len(ws._images), ws["A1"].value),(1,"pending"))

    def test_image_copy_sheet(self):
        """复制同名整表后，项目 PNG 应仍在目标工作表。"""
        source=image_book(self.root)
        dst=book([["before"]])
        M.replace_sheet_in_workbook(sheet(source),dst)
        self.assertEqual(len(self.save_read(dst)._images),1)


class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp, close_window, wait = p.Gui.setUp, p.Gui.close_window, p.Gui.wait
    create, pair, open_books = p.Gui.create, p.Gui.pair, p.Gui.open_books
    copy_right_cell, save = p.Gui.copy_right_cell, p.Gui.save
    select_from_right = p.Gui.select_from_right

    def rename(self, new_name, old_name="Data"):
        with patch.object(QInputDialog, "getText", return_value=(new_name,True)):
            self.w.bottom_bar._on_tab_double_clicked(old_name)
            self.wait()

    def test_rename_literal(self):
        """工作表改名不能改写作为文本保存的跨表表达式。"""
        src=book([[1]])
        cell=src.create_sheet("Summary")["A1"]
        cell.value="=Data!A1"
        cell.data_type="s"
        self.open_books(src,book([[1]]))
        self.rename("Prices")
        self.save()
        cell=load_workbook(self.w.left_path)["Summary"]["A1"]
        self.assertEqual((cell.value,cell.data_type), ("=Data!A1","s"))

    def test_rename_quoted(self):
        """对照。旧名含空格，新名含单引号，真实公式及内部字符串应正确转义。"""
        src=book([[1]],"Data 页")
        src.create_sheet("Summary")["A1"]="""=IF('Data 页'!A1>0,'Data 页'!A1,"Data 页!A1")"""
        self.open_books(src,book([[1]],"Data 页"))
        self.rename("O'Brien","Data 页")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("O'Brien",wb.sheetnames)
        self.assertEqual(wb["Summary"]["A1"].value,
                         """=IF('O''Brien'!A1>0,'O''Brien'!A1,"Data 页!A1")""")

    def test_rename_defined_name(self):
        """改名后工作簿级定义名称必须指向存在的工作表。"""
        src=book([[1]])
        src.defined_names.add(DefinedName("Amount", attr_text="'Data'!$A$1"))
        src.create_sheet("Summary")["A1"]="=Amount*2"
        self.open_books(src,book([[1]]))
        self.rename("Prices")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("Prices",wb.sheetnames)
        self.assertEqual(list(wb.defined_names["Amount"].destinations),[("Prices","$A$1")])

    def test_rename_case_reference(self):
        """表名引用与实际名称仅大小写不同，改名仍须更新。"""
        src=book([[1]])
        src.create_sheet("Summary")["A1"]="=data!A1"
        self.open_books(src,book([[1]]))
        self.rename("Prices")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("Prices",wb.sheetnames)
        self.assertIn("Prices",wb["Summary"]["A1"].value)

    def test_rename_array(self):
        """改名不能把多单元格数组公式退化成单个普通公式。"""
        src=book([[1],[2]])
        src.create_sheet("Summary")["A1"]=ArrayFormula(ref="A1:A2",text="=Data!A1:A2*2")
        self.open_books(src,book([[1]]))
        self.rename("Prices")
        self.save()
        cell=load_workbook(self.w.left_path)["Summary"]["A1"]
        self.assertIsInstance(cell.value,ArrayFormula)
        self.assertEqual(cell.value.ref,"A1:A2")
        self.assertIn("Prices",cell.value.text)

    def test_rename_case_only(self):
        """只改大小写时应完整提交或完整回退，标签和左右工作簿需一致。"""
        self.pair([["left"]],[["right"]])
        self.rename("data")
        names=(self.w.left_wb.sheetnames, self.w.right_wb.sheetnames,
               self.w.bottom_bar.get_sheet_names(), self.w.left_sheet_combo.currentText())
        self.assertIn(names,[(["Data"],["Data"],["Data"],"Data"),(["data"],["data"],["data"],"data")])

    def test_reorder_cell_formula(self):
        """右键复制单个重排过的 Total，引用必须移到目标的 Price 和 Qty。"""
        self.pair([["ID","Total","Price","Qty"],[1,0,10,2]],
                  [["ID","Price","Qty","Total"],[1,10,2,"=B2*C2"]])
        self.copy_right_cell(1,1)
        self.save()
        self.assertEqual(load_workbook(self.w.left_path).active["B2"].value,"=C2*D2")

    def test_first_prev_only_cols(self):
        """初次点上一差异应定位到最后一个新增列。"""
        self.pair([["ID","name"],[1,"alice"]],[["ID","Qty","name","Price"],[1,2,"alice",3]])
        self.w.prev_diff()
        self.assertEqual(self.w.right_table.currentColumn(),3)

    def test_released_after_pair_reopen(self):
        """双侧均打开后连续换左文件，任务完成后旧工作簿应释放。"""
        self.pair([["ID","v"],[1,0]],[["ID","v"],[1,99]])
        books=[]
        for i in range(12):
            books.append(weakref.ref(self.w.left_wb))
            self.w.load_file("left",self.create(f"replacement-{i}",[["ID","v"],[1,i+1]]))
            self.wait()
        for _ in range(10):
            self.app.processEvents()
            QCoreApplication.sendPostedEvents(None,QEvent.DeferredDelete)
            time.sleep(.005)
            gc.collect()
        active=len(getattr(self.w,"_active_workers",()))
        self.assertEqual(active,0)
        alive=sum(r() is not None for r in books)
        print(f"finished, active workers={active}, old workbooks alive={alive}/{len(books)}", flush=True)
        self.assertEqual(alive,0)

    def test_swapped_reference_in_merge(self):
        """外部合并后互换左右再换参考文件，仅输出应变化。"""
        files=[self.create(n,[["ID","v"],[1,i]]) for i,n in enumerate(("out","local","remote","extra"))]
        self.w.load_merge_files(files[1],files[2],files[0])
        self.wait()
        self.copy_right_cell(1,1)
        self.w.swap_sides()
        self.wait()
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Save):
            self.w.load_file("left",files[3])
            self.wait()
            self.save("保存右侧")
        self.assertEqual([load_workbook(path).active["B2"].value for path in files],[2,1,2,3])

    def test_output_collides_with_input(self):
        """外部合并输出与右输入同路径时，拒绝覆盖并保留左侧修改。"""
        src=self.create("left",[["ID","v"],[1,1]])
        ref=self.create("right",[["ID","v"],[1,2]])
        before=Path(ref).read_bytes()
        self.w.load_merge_files(src,ref,ref)
        self.wait()
        self.copy_right_cell(1,1)
        self.save("保存左侧")
        self.assertTrue(self.w._dirty["left"])
        self.assertTrue(before==Path(ref).read_bytes())

    def test_partial_cells(self):
        """批量复制两个格子，第二个报错时要显示已写入的部分或完整回滚。"""
        self.pair([["ID","A","B"],[1,10,20]],[["ID","A","B"],[1,11,21]])
        real=M.copy_single_cell
        def fail(source,src_i,col,*a,**kw):
            if col==2:
                raise ValueError("simulated failure at C")
            return real(source,src_i,col,*a,**kw)
        with patch.object(M,"copy_single_cell",side_effect=fail):
            self.select_from_right([(1,1),(1,2)],self.w._ctx_copy_single_cell)
        state=(self.w.left_wb.active["B2"].value,self.w.left_table.item(1,1).text(),self.w._dirty["left"])
        self.assertIn(state,[(10,"10",False),(11,"11",True)])


    def test_partial_columns(self):
        """批量复制两列，第二列报错时要显示已写入的部分或完整回滚。"""
        self.pair([["ID","A","B"],[1,10,20]],[["ID","A","B"],[1,11,21]])
        real=M.copy_column_to_other
        def fail(source,src_col,*a,**kw):
            if src_col==2:
                raise ValueError("simulated failure at column C")
            return real(source,src_col,*a,**kw)
        with patch.object(M,"copy_column_to_other",side_effect=fail):
            self.select_from_right([(1,1),(1,2)],self.w._ctx_copy_column)
        state=(self.w.left_wb.active["B2"].value,self.w.left_table.item(1,1).text(),self.w._dirty["left"])
        self.assertIn(state,[(10,"10",False),(11,"11",True)])

    def test_partial_within_row(self):
        """单行复制已写入数值后样式复制失败。界面与未保存状态仍需反映真实修改。"""
        self.pair([["ID","A"],[1,10]],[["ID","A"],[1,11]])
        real=L.copy_cell_style
        def fail(src,tgt):
            if src.coordinate=="B2":
                raise ValueError("simulated failure applying B2 style")
            return real(src,tgt)
        with patch.object(L,"copy_cell_style",side_effect=fail):
            self.select_from_right([(1,0)],self.w._ctx_copy_row)
        state=(self.w.left_wb.active["B2"].value,self.w.left_table.item(1,1).text(),self.w._dirty["left"])
        self.assertIn(state,[(10,"10",False),(11,"11",True)])

    def test_save_switch_reload_failure(self):
        """换表保存已写入成功但收尾重载失败时，要停止切换。"""
        l=book([["ID","v"],[1,10]])
        r=book([["ID","v"],[1,11]])
        for wb in (l,r):
            wb.create_sheet("Other")["A1"]="test"
        self.open_books(l,r)
        self.copy_right_cell(1,1)
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Save), \
             patch.object(self.w,"_reload_workbook",return_value=False):
            self.w.left_sheet_combo.setCurrentText("Other")
            self.wait()
        self.assertEqual(load_workbook(self.w.left_path).active["B2"].value,11)
        self.assertEqual((self.w.left_sheet_name,self.w.left_sheet_combo.currentText()),("Data","Data"))


    def test_delete_sheet_cache(self):
        """删除仅左侧存在的明细表后，汇总页不能继续给出删除前的缓存结果。"""
        src=book([["Total"],["=Details!A1*2"]],"Summary")
        src.create_sheet("Details")["A1"]=40
        left=p.cached_book(self.root/"summary.xlsx",src,{"A2":(80,"n")})
        other=book([["Total"],[0]],"Summary")
        other.save(self.root/"other.xlsx")
        self.w.load_file("left",left)
        self.wait()
        self.w.load_file("right",str(self.root/"other.xlsx"))
        self.wait()
        self.w._switch_to_sheet("Details")
        self.wait()
        self.assertIsNone(self.w.right_sheet_data)
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Yes):
            self.w._ctx_delete_whole_sheet()
            self.wait()
        self.save()
        wb=load_workbook(left)
        if "Details" in wb.sheetnames:
            return
        cached=load_workbook(left,data_only=True)["Summary"]["A2"].value
        actual=(wb["Summary"]["A2"].value,cached,wb.calculation.fullCalcOnLoad)
        print("removed Details, Summary A2 (formula, cache, fullCalcOnLoad) =",actual,flush=True)
        self.assertNotEqual(cached,80)
        self.assertTrue(wb.calculation.fullCalcOnLoad or cached=="#REF!")

    def test_image_saveas_then_save(self):
        """图片源表已修改，先另存再正常保存，两个文件都应可用。"""
        image_book(self.root)
        left=self.root/"source-png.xlsx"
        newfile=self.root/"copy-png.xlsx"
        self.w.load_file("left",str(left))
        self.wait()
        self.w.load_file("right",self.create("r",[["edited"]]))
        self.wait()
        self.copy_right_cell(0,0)
        self.assertTrue(self.w._dirty["left"])
        with patch.object(QFileDialog,"getSaveFileName",return_value=(str(newfile),"")):
            self.w.save_as()
        self.wait()
        copy=load_workbook(newfile)
        self.assertEqual((copy.active["A1"].value,len(copy.active._images)),("edited",1))
        with patch.object(QMessageBox, "critical", return_value=QMessageBox.Ok) as dialog:
            self.save()
            if dialog.called:
                print("save after save_as:",dialog.call_args.args[2],flush=True)
        disk=load_workbook(left)
        self.assertEqual((disk.active["A1"].value,len(disk.active._images),self.w._dirty["left"]),
                         ("edited",1,False))

    def test_cache_zero_known(self):
        """对照。相同公式的缓存为 0 和 5 时仍须识别真实结果差异。"""
        for s,v in [("left",0),("right",5)]:
            path=p.cached_book(self.root/f"{s}.xlsx",book([["ID","result"],[1,"=SUM(A2)"]]),{"B2":(v,"n")})
            self.w.load_file(s,path)
            self.wait()
        self.assertEqual(self.w.diff_result.diff_cell_set,{(1,1)})


if __name__=="__main__":
    unittest.main()
