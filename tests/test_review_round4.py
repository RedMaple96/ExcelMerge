"""ExcelMerge 第四轮验收。在项目根目录运行 python3 -B /path/to/round4.py -v。
需要同目录 round3.py、recheck.py、review_regressions.py。仅操作合成文件。
"""
import os
import sys
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0,str(Path.cwd()))
os.environ["QT_QPA_PLATFORM"]="offscreen"
try:
    from . import test_review_round3 as p
except ImportError:  # unittest discover -s tests
    import test_review_round3 as p
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from PySide6.QtWidgets import QMessageBox

book, merge, sheet, L, C, M = p.book, p.merge, p.sheet, p.L, p.C, p.M

def orders():
    header=["ID","Price","Qty","Total"]
    return ([header,[1,10,2,"=B2*C2"],[2,50,3,"=B3*C3"]],
            [header,[2,50,3,0],[1,10,2,0]])

def reordered():
    return ([["ID","Total","Price","Qty"],[1,0,10,2]],
            [["ID","Price","Qty","Total"],[1,10,2,"=B2*C2"]])

def note():
    a=[["ID","v","sum","note"],[1,10,"=SUM($B$2:$B$3)","old"],[2,30,0,"-"]]
    b=[x[:] for x in a]
    b[1][-1]="new"
    return a,b

def disjoint(formula):
    return ([["ID","A","Result","B"],[1,10,0,2]],
            [["ID","A","B","Result"],[1,10,2,formula]])

def insert_column():
    a=book([["ID","Name"],[1,"keep"]])
    b=book([["ID","Extra","Name"],[1,"joined",None]])
    b.active.merge_cells("B2:C2")
    return a,b

def insert_row():
    a=book([["ID","Name"],[2,"keep"]])
    b=book([["ID","Name"],[1,"joined"],[2,None]])
    b.active.merge_cells("B2:B3")
    return a,b

class Core(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)

    def read(self,wb):
        path=self.root/"result.xlsx"
        L.save_workbook(wb,str(path))
        return load_workbook(path)

    def test_note_only_range(self):
        """仅同步备注，原有 SUM 绝对范围必须原样保留。"""
        ws=self.read(merge(*note())).active
        self.assertEqual((ws["C2"].value,ws["D2"].value),("=SUM($B$2:$B$3)","new"))

    def test_unused_target_formula(self):
        """左覆盖时 ID 顺序不同，只改备注也不能改写目标独有列内的原有公式。"""
        dst=[["ID","Price","note","Total"],[2,50,"old","=B2*2"],[1,10,"old","=B3*2"]]
        src=[["ID","Price","note"],[1,10,"new"],[2,50,"new"]]
        ws=self.read(merge(dst,src,"left")).active
        self.assertEqual((ws["D2"].value,ws["D3"].value),("=B2*2","=B3*2"),list(ws.values))

    def test_pinned_range_insert(self):
        """前方插列后，区域地址和美元符号都要正确。"""
        src=[["ID","Extra","Price","Total"],[1,5,10,"=SUM($C$2:$C$3)"],[2,8,50,0]]
        dst=[["ID","Price","Total"],[1,10,0],[2,50,0]]
        ws=self.read(merge(dst,src)).active
        self.assertEqual(ws["D2"].value,"=SUM($C$2:$C$3)")

    def test_countif_arity(self):
        """区域分离后，COUNTIF 仍需两个参数或等价改写，禁止多出一个参数。"""
        ws=self.read(merge(*disjoint('=COUNTIF(B2:C2,">0")'))).active
        self.assertNotEqual(ws["C2"].value,'=COUNTIF(B2,D2,">0")')
        self.assertNotIn("C2",ws["C2"].value)
        self.assertNotIn("B2:D2",ws["C2"].value)
        self.assertIn("B2",ws["C2"].value)
        self.assertIn("D2",ws["C2"].value)

    def test_index_order(self):
        """输入 A 和 B 交换位置，INDEX 的第一个元素仍应取 A。"""
        dst=[["ID","B","A","Result"],[1,20,10,0]]
        src=[["ID","A","B","Result"],[1,10,20,"=INDEX(B2:C2,1,1)"]]
        ws=self.read(merge(dst,src)).active
        self.assertNotIn(ws["D2"].value,["=INDEX(B2:C2,1,1)","=INDEX(C2:B2,1,1)"],list(ws.values))

    def test_sum_disjoint_control(self):
        """对照。分离的 SUM 引用应排除位于中间的公式自身。"""
        ws=self.read(merge(*disjoint("=SUM(B2:C2)"))).active
        self.assertIn(ws["C2"].value,("=SUM(B2,D2)","=B2+D2"))

    def test_text_inside_formula_control(self):
        """对照。公式内写成范围的字符串常量不应被改写。"""
        ws=self.read(merge(*disjoint('=IF(B2>0,"B2:C2",C2)'))).active
        self.assertEqual(ws["C2"].value,'=IF(B2>0,"B2:C2",D2)')

    def test_moved_array(self):
        """插列移动已有数组公式，保留数组对象、范围和引用。"""
        dst=book([["ID","Qty","Result"],[1,10,None],[2,20,None]])
        dst.active["C2"]=ArrayFormula(ref="C2:C3",text="=B2:B3*2")
        src=book([["ID","New","Qty"],[1,8,10],[2,9,20]])
        ws=self.read(merge(dst,src)).active
        cell=ws["D2"]
        print("array:",type(cell.value).__name__,getattr(cell.value,"ref",None),getattr(cell.value,"text",cell.value),flush=True)
        self.assertIsInstance(cell.value,ArrayFormula)
        self.assertEqual((cell.value.ref,cell.value.text),("D2:D3","=C2:C3*2"))

    def test_unchanged_array(self):
        """仅更新其他列的备注，原数组及其范围应保持不变。"""
        dst=book([["ID","Qty","note","Result"],[1,10,"old",None],[2,20,"-",None]])
        dst.active["D2"]=ArrayFormula(ref="D2:D3",text="=$B$2:$B$3*2")
        src=book([["ID","Qty","note"],[1,10,"new"],[2,20,"-"]])
        ws=self.read(merge(dst,src)).active
        self.assertIsInstance(ws["D2"].value,ArrayFormula)
        self.assertEqual(ws["D2"].value.ref,"D2:D3")

    def test_delete_inside_sum(self):
        """删除求和范围中间一行时，不能把下一条 900 纳入求和。"""
        d=sheet([["ID","v","result"],[1,10,"=SUM(B2:B4)"],[2,20,None],[3,30,None],[4,900,None]])
        M.delete_row(d,2)
        ws=self.read(d.worksheet.parent).active
        self.assertEqual(ws["C2"].value,"=SUM(B2:B3)",list(ws.values))

    def test_delete_referenced_column(self):
        """删除被直接引用的列，不能让公式变成自引用。"""
        d=sheet([["ID","Price","Total"],[1,10,"=B2*2"]])
        M.delete_column(d,1)
        ws=self.read(d.worksheet.parent).active
        self.assertNotEqual(ws["B2"].value,"=B2*2",list(ws.values))

    def test_delete_other_sheet_reference(self):
        """明细表删行时，汇总页引用应跟随保留的原记录。"""
        wb=book([["ID","v"],[1,10],[2,20],[3,900]],"Details")
        wb.create_sheet("Summary")["A1"]="=Details!B3"
        M.delete_row(sheet(wb),1)
        saved=self.read(wb)
        self.assertEqual(saved["Summary"]["A1"].value.replace("'",""),"=Details!B2",list(saved["Details"].values))

    def test_delete_control(self):
        """对照。删除前一列时，向左移动的同一行公式引用同步更新。"""
        d=sheet([["ID","extra","Price","Total"],[1,999,50,"=C2*2"]])
        M.delete_column(d,1)
        ws=self.read(d.worksheet.parent).active
        self.assertEqual(ws["C2"].value,"=B2*2")

    def test_append_after_style(self):
        """目标下方只有格式的行不应使新公式错引到空白行。"""
        dst=book([["ID","Price","Total"],[1,10,0]])
        dst.active["A6"].number_format="0.000"
        src=[["ID","Price","Total"],[1,10,0],[2,20,"=B3*2"]]
        ws=self.read(merge(dst,src,"append")).active
        row=next(i for i,v in enumerate(ws.values,1) if v[0]==2)
        self.assertEqual(ws.cell(row,3).value,f"=B{row}*2",list(ws.values))

    def test_compare_after_reorder(self):
        """同一段公式文本在不同列序中引用的字段不同，不能判为完全一致。"""
        a=sheet([["ID","Qty","Amount","Price"],[1,2,20,"=B2/C2"]])
        b=sheet([["ID","Amount","Qty","Price"],[1,20,2,"=B2/C2"]])
        result=C.compare_sheets(a,b,key_cols=[0])
        self.assertTrue(result.has_differences(),result.stats)


samples=None

class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp, close_window, wait = p.Gui.setUp, p.Gui.close_window, p.Gui.wait
    create, pair, open_books = p.Gui.create, p.Gui.pair, p.Gui.open_books
    copy_right_cell, save = p.Gui.copy_right_cell, p.Gui.save
    select_from_right, rename=p.Gui.select_from_right,p.Gui.rename

    def load(self,left,right):
        self.w.key_cols=[0]
        self.open_books(*[book(b) if isinstance(b,list) else b for b in (left,right)])
        self.inputs=[Path(path).read_bytes() for path in (self.w.left_path,self.w.right_path)]

    def wins(self,side="right"):
        action=self.w.merge_right_wins if side=="right" else self.w.merge_left_wins
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Yes):
            action()
        self.wait()

    def saved(self,which="left",label=None,expected=None):
        self.save()
        path=Path(self.w.left_path if which=="left" else self.w.right_path)
        other=Path(self.w.right_path if which=="left" else self.w.left_path)
        self.assertEqual(other.read_bytes()==self.inputs[1 if which=="left" else 0],True)
        self.assertFalse(self.w._dirty[which])
        if samples and label:
            folder=samples/label
            folder.mkdir()
            for i,side in enumerate(("left","right")):
                (folder/(side+".xlsx")).write_bytes(self.inputs[i])
            (folder/"actual.xlsx").write_bytes(path.read_bytes())
            expected.save(folder/"expected.xlsx")
        return load_workbook(path).active

    def test_left_wins_order(self):
        """左覆盖。两侧 ID 行序不同，公式应取目标记录自己的 Price 和 Qty。"""
        self.load(*orders())
        self.wins("left")
        expected=book([orders()[0][0],[2,50,3,"=B2*C2"],[1,10,2,"=B3*C3"]])
        ws=self.saved("right","01-left-wins",expected)
        self.assertEqual([ws["D2"].value,ws["D3"].value],["=B2*C2","=B3*C3"],list(ws.values))

    def test_right_wins_order(self):
        """对照。反方向使用同样的主键及行序。"""
        self.load(*orders()[::-1])
        self.wins()
        ws=self.saved()
        self.assertEqual([ws["D2"].value,ws["D3"].value],["=B2*C2","=B3*C3"],list(ws.values))

    def test_right_wins_note(self):
        """窗口中右覆盖只修改备注，保存后原公式仍须保留美元符号。"""
        self.load(*note())
        self.wins()
        ws=self.saved("left","02-absolute-range",book(note()[1]))
        self.assertEqual((ws["D2"].value,ws["C2"].value),("new","=SUM($B$2:$B$3)"))

    def test_copy_row_formula(self):
        """右键整行复制，列重排时 Total 不能引用自身。"""
        self.load(*reordered())
        self.select_from_right([(1,1)],self.w._ctx_copy_row)
        expected=book([reordered()[0][0],[1,"=C2*D2",10,2]])
        ws=self.saved("left","03-copy-row",expected)
        self.assertEqual(ws["B2"].value,"=C2*D2",list(ws.values))

    def test_copy_col_formula(self):
        """右键整列复制时，重排后的 Total 仍应使用目标 Price 和 Qty。"""
        self.load(*reordered())
        self.select_from_right([(1,1)],self.w._ctx_copy_column)
        ws=self.saved()
        self.assertEqual(ws["B2"].value,"=C2*D2",list(ws.values))

    def test_copy_cell_control(self):
        """对照。右键单格复制与整行整列使用相同输入。"""
        self.load(*reordered())
        self.copy_right_cell(1,1)
        self.assertEqual(self.saved()["B2"].value,"=C2*D2")

    def test_copy_merged_column(self):
        """仅复制新增列，跨到相邻列的合并区不得清空未选择的 Name。"""
        self.load(*insert_column())
        self.assertEqual(self.w.diff_result.aligned_cols[1].status,"right_only")
        self.select_from_right([(1,1)],self.w._ctx_copy_column)
        expected=book([["ID","Extra","Name"],[1,"joined","keep"]])
        ws=self.saved("left","04-merged-column",expected)
        self.assertIn("keep",list(ws.values)[1],(list(ws.values),str(ws.merged_cells)))

    def test_copy_merged_row(self):
        """仅复制新增行，纵向合并区不得清空已有 ID 2 的未选择数据。"""
        self.load(*insert_row())
        self.assertEqual(self.w.diff_result.aligned_rows[1].status,"right_only")
        self.select_from_right([(1,1)],self.w._ctx_copy_row)
        ws=self.saved()
        self.assertEqual(dict(list(ws.values)[1:]).get(2),"keep",(list(ws.values),str(ws.merged_cells)))


    def test_bad_range_countif(self):
        """右覆盖时，被分开的 COUNTIF 区域不能变成三个参数。"""
        left,right=disjoint('=COUNTIF(B2:C2,">0")')
        self.load(left,right)
        self.wins()
        expected=book(left)
        expected.active["C2"]='=COUNTIF(B2,">0")+COUNTIF(D2,">0")'
        ws=self.saved("left","05-countif",expected)
        self.assertNotEqual(ws["C2"].value,'=COUNTIF(B2,D2,">0")')
        self.assertNotIn("C2",ws["C2"].value)
        self.assertNotIn("B2:D2",ws["C2"].value)
        self.assertIn("B2",ws["C2"].value)
        self.assertIn("D2",ws["C2"].value)

    def test_rename_sheet_local_name(self):
        """工作表自身的定义名称引用其他工作表，改名后应指向新表。"""
        left=book([[7]])
        summary=left.create_sheet("Summary")
        summary.defined_names.add(DefinedName("LocalValue",attr_text="'Data'!$A$1"))
        summary["A1"]="=LocalValue"
        self.load(left,book([[7]]))
        self.rename("Prices")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("Prices",wb.sheetnames)
        self.assertEqual(list(wb["Summary"].defined_names["LocalValue"].destinations),[("Prices","$A$1")])

    def test_rename_validation(self):
        """重命名后，下拉数据验证的列表来源也应使用新表名。"""
        left=book([["a"],["b"]])
        ws=left.create_sheet("Summary")
        v=DataValidation(type="list",formula1="'Data'!$A$1:$A$2")
        ws.add_data_validation(v)
        v.add("C1")
        self.load(left,book([["a"]]))
        self.rename("Prices")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("Prices",wb.sheetnames)
        self.assertIn("Prices",wb["Summary"].data_validations.dataValidation[0].formula1)

    def test_rename_global_control(self):
        """对照。工作簿定义名称和普通公式中的大小写变体。"""
        left=book([[7]])
        left.defined_names.add(DefinedName("GlobalValue",attr_text="'DATA'!$A$1"))
        left.create_sheet("Summary")["A1"]="=data!A1"
        self.load(left,book([[7]]))
        self.rename("Prices")
        self.save()
        wb=load_workbook(self.w.left_path)
        self.assertIn("Prices",wb["Summary"]["A1"].value)
        self.assertEqual(list(wb.defined_names["GlobalValue"].destinations),[("Prices","$A$1")])

    def test_delete_dangling_sheet(self):
        """删除被其他表引用的明细页，需阻止删除或明确处理失效引用。"""
        left=book([["=Details!A1*2"]],"Summary")
        left.create_sheet("Details")["A1"]=40
        self.load(left,book([[80]],"Summary"))
        self.w._switch_to_sheet("Details")
        self.wait()
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Yes):
            self.w._ctx_delete_whole_sheet()
            self.wait()
        self.save()
        wb=load_workbook(self.w.left_path)
        if "Details" not in wb.sheetnames:
            self.assertNotIn("Details!",str(wb["Summary"]["A1"].value).replace("'",""))

    def test_no_change_when_fault_before_copy(self):
        """复制前立即抛错，无实际写入时不应被标记为未保存。"""
        self.load([["ID","n"],[1,0]],[["ID","n"],[1,1]])
        with patch.object(M,"copy_single_cell",side_effect=ValueError("before any changes")) as f:
            self.copy_right_cell(1,1)
            self.assertTrue(f.called)
        self.assertEqual((self.w.left_wb.active["B2"].value,self.w._dirty["left"]),(0,False))

    def test_manual_insert_row_ref(self):
        """只右键复制缺失行后，已有记录的计算列仍应引用同一 ID。"""
        self.load([["ID","n","v"],[1,1,0],[3,30,"=B3*2"]],
                  [["ID","n","v"],[1,1,0],[2,20,"=B3*2"],[3,30,"=B4*2"]])
        self.assertEqual(self.w.diff_result.aligned_rows[2].status,"right_only")
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        ws=self.saved()
        self.assertEqual((ws["A4"].value,ws["C4"].value),(3,"=B4*2"),list(ws.values))

    def test_delete_inside_sum_gui(self):
        """右键删除虚拟空行对应的左侧记录，原范围以外的 900 不应计入求和。"""
        left=[["ID","v","sum"],[1,10,"=SUM(B2:B4)"],[2,20,None],[3,30,None],[4,900,None]]
        right=[["ID","v","sum"],[1,10,"=SUM(B2:B3)"],[3,30,None],[4,900,None]]
        self.load(left,right)
        self.assertEqual(self.w.diff_result.aligned_rows[2].status,"left_only")
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        ws=self.saved("left","06-delete-row",book(right))
        self.assertEqual(ws["C2"].value,"=SUM(B2:B3)",list(ws.values))


if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        samples=Path(tempfile.mkdtemp(prefix="ExcelMerge-4-samples-"))
        print("samples",samples,flush=True)
    unittest.main()
