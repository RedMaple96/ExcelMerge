"""第五轮独立回归。项目副本根目录运行 python3 -B /path/to/round5.py -v。
同目录需 round4、round3、recheck、review_regressions。--samples 在临时目录保留窗口产物。
只用合成工作簿。精确公式为本例可验证写法，等价实现应另核对求值结果及引用后调整断言。
"""
import sys
import tempfile
from pathlib import Path
import unittest
from unittest.mock import patch
try:
    from . import test_review_round4 as p
except ImportError:  # unittest discover -s tests
    import test_review_round4 as p
from openpyxl import load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from PySide6.QtWidgets import QMessageBox
book,merge,sheet,L,C,M=p.book,p.merge,p.sheet,p.L,p.C,p.M

def ratio():
    return ([["ID","Qty","Amount","Price"],[1,2,20,"=B2/C2"]],
            [["ID","Amount","Qty","Price"],[1,20,2,"=B2/C2"]])

def note(formula):
    a=[["ID","A","B","Result","Note"],[1,10,2,formula,"old"],[2,30,50,0,"same"]]
    b=[r[:] for r in a]
    b[1][-1]="new"
    return a,b

def column():
    return ([["ID","Price","Total"],[1,10,"=B2*2"]],
            [["ID","New","Price","Total"],[1,50,10,"=C2*2"]])

def detail():
    a=book([["ID","v"],[1,10],[3,90]],"Details")
    a.create_sheet("Summary")["A1"]="=Details!B3"
    b=book([["ID","v"],[1,10],[2,20],[3,90]],"Details")
    return a,b

def joined_rows():
    a=book([["ID","v"],[1,"old"]])
    b=book([["ID","v"],[1,"old"],[2,"joined"],[3,None]])
    b.active.merge_cells("B3:B4")
    return a,b

def row():
    return ([["ID","n","v"],[1,1,0],[3,30,"=B3*2"]],
            [["ID","n","v"],[1,1,0],[2,20,"=B3*2"],[3,30,"=B4*2"]])

class Core(unittest.TestCase):
    setUp,read=p.Core.setUp,p.Core.read

    def test_diff_ratio(self):
        """列互换且公式同文时，比较应标出单价差异。"""
        a,b=ratio()
        self.assertIn((1,3),C.compare_sheets(sheet(a),sheet(b),key_cols=[0]).diff_cell_set)

    def test_diff_rows_only(self):
        """仅交换 ID 顺序，同样的 B2 在两份表分别引用 ID 2 和 ID 1，必须报差异。"""
        a=[["ID","Amount","Price"],[2,200,0],[1,20,"=B2/2"]]
        b=[["ID","Amount","Price"],[1,20,"=B2/2"],[2,200,0]]
        d=C.compare_sheets(sheet(a),sheet(b),key_cols=[0])
        self.assertIn((2,2),d.diff_cell_set,(d.stats,d.diff_cell_set))

    def test_diff_rows_overwrite(self):
        """仅交换 ID 顺序，覆盖后 ID 1 必须引用自身的 20。"""
        a=[["ID","Amount","Price"],[2,200,0],[1,20,"=B2/2"]]
        b=[["ID","Amount","Price"],[1,20,"=B2/2"],[2,200,0]]
        ws=self.read(merge(a,b)).active
        self.assertEqual((ws["A3"].value,ws["C3"].value),(1,"=B3/2"),list(ws.values))

    def test_diff_rows_control(self):
        """对照。目标原值是常量时按 ID 写入公式。"""
        a=[["ID","Amount","Price"],[2,200,0],[1,20,0]]
        b=[["ID","Amount","Price"],[1,20,"=B2/2"],[2,200,0]]
        ws=self.read(merge(a,b)).active
        self.assertEqual((ws["A3"].value,ws["C3"].value),(1,"=B3/2"))

    def test_index_literal(self):
        """备注变化，公式内的 INDEX 文本常量应原样保留。"""
        f='="INDEX(B2:C3,2,2)"'
        self.assertEqual(self.read(merge(*note(f))).active["D2"].value,f)

    def test_index_line_control(self):
        """对照。备注变化，单行 INDEX 引用不变。"""
        f="=INDEX(B2:C2,1,1)"
        self.assertEqual(self.read(merge(*note(f))).active["D2"].value,f)

    def test_index_swap(self):
        """输入列倒序后，INDEX 第一个值应动态取自 C2，不能将地址塞入数组常量。"""
        a=[["ID","B","A","Result"],[1,20,10,0]]
        b=[["ID","A","B","Result"],[1,10,20,"=INDEX(B2:C2,1,1)"]]
        f=self.read(merge(a,b)).active["D2"].value
        self.assertIn(f,("=C2","=INDEX(B2:C2,1,2)","=INDEX(C2,1,1)"),f)

    def test_index_split(self):
        """区域拆开后 INDEX 的第 2 个输入应指向 D2。"""
        f=self.read(merge(*p.disjoint("=INDEX(B2:C2,1,2)"))).active["C2"].value
        self.assertIn(f,("=D2","=INDEX(D2,1,1)"),f)

    def test_countif_control(self):
        """对照。简单 COUNTIF 拆分后两个正数各计一次。"""
        f=self.read(merge(*p.disjoint('=COUNTIF(B2:C2,">0")'))).active["C2"].value
        expr='COUNTIF(B2,">0")+COUNTIF(D2,">0")'
        self.assertIn(f,("="+expr,"=("+expr+")"))

    def test_countif_nested(self):
        """COUNTIF 的条件内有 MAX，不能将原范围拆成额外参数。"""
        f=self.read(merge(*p.disjoint("=COUNTIF(B2:C2,MAX(B2:C2))"))).active["C2"].value
        expr="COUNTIF(B2,MAX(B2,D2))+COUNTIF(D2,MAX(B2,D2))"
        self.assertIn(f,("="+expr,"=("+expr+")"),f)

    def test_mixed_range(self):
        """同一连续区域右移一列后，两个端点分别保留绝对列和绝对行。"""
        a,b=p.reordered()
        b[1][-1]="=SUM($B2:C$2)"
        f=self.read(merge(a,b)).active["B2"].value
        self.assertEqual(f,"=SUM($C2:D$2)")

    def test_split_fixed(self):
        """绝对范围被拆成两个单元格后，引用仍须固定。"""
        f=self.read(merge(*p.disjoint("=SUM($B$2:$C$2)"))).active["C2"].value
        self.assertIn(f,("=SUM($B$2,$D$2)","=$B$2+$D$2"))

    def test_explicit_sheet_ref(self):
        """同一张表内写明表名的引用也要跟随删行后的记录。"""
        a=sheet([["ID","Amount","Price"],[1,20,0],[2,200,"=Data!B3/2"],[3,900,0]])
        M.delete_row(a,1)
        ws=self.read(a.worksheet.parent).active
        self.assertIn(ws["C2"].value.replace("'",""),("=Data!B2/2","=B2/2"),list(ws.values))

    def test_delete_array(self):
        """数组公式上方删除一行，应保留数组对象并移动输出范围。"""
        a=book([["ID","n","v"],[1,1,None],[2,20,None],[3,30,None]])
        a.active["C3"]=ArrayFormula(ref="C3:C4",text="=B3:B4*2")
        M.delete_row(sheet(a),1)
        v=self.read(a).active["C2"].value
        self.assertEqual((type(v).__name__,getattr(v,"ref",None),getattr(v,"text",v)),
                         ("ArrayFormula","C2:C3","=B2:B3*2"))

    def test_cross_insert_col(self):
        """明细插列后，汇总表需继续指向原 Price。"""
        left,right=column()
        a=book(left,"Details")
        a.create_sheet("Summary")["A1"]="=Details!B2"
        wb=self.read(merge(a,book(right,"Details")))
        self.assertEqual((wb["Details"]["C2"].value,wb["Summary"]["A1"].value.replace("'","")),
                         (10,"=Details!C2"))

    def test_whole_merge_cols(self):
        """批量新增两列完整包含横向合并区，应保留该合并区。"""
        a=book([["ID","v"],[1,"old"]])
        b=book([["ID","v","A","B"],[1,"old","joined",None]])
        b.active.merge_cells("C2:D2")
        ws=self.read(merge(a,b)).active
        self.assertEqual((ws["C2"].value,str(ws.merged_cells)),("joined","C2:D2"))

    def test_whole_merge_control(self):
        """对照。只插入一行，该行内部横向合并区可以保留。"""
        a=book([["ID","v","A"],[1,"old","keep"]])
        b=book([["ID","v","A"],[1,"old","keep"],[2,"joined",None]])
        b.active.merge_cells("B3:C3")
        ws=self.read(merge(a,b)).active
        self.assertEqual((ws["B3"].value,str(ws.merged_cells)),("joined","B3:C3"))


class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved=p.Gui.load,p.Gui.wins,p.Gui.saved

    def test_ratio_right(self):
        """右覆盖左。相同公式原文、不同列序，单价应为金额除以数量。"""
        a,b=ratio()
        self.load(a,b)
        before=self.w.diff_result.diff_cell_set
        self.wins()
        expected=book(a)
        expected.active["D2"]="=C2/B2"
        ws=self.saved("left","01-ratio",expected)
        self.assertEqual(ws["D2"].value,"=C2/B2",(list(ws.values),before,self.w.diff_result.diff_cell_set))

    def test_ratio_left(self):
        """左覆盖右。相同公式原文、不同列序，单价也应为金额除以数量。"""
        a,b=ratio()
        self.load(b,a)
        self.wins("left")
        ws=self.saved("right")
        self.assertEqual(ws["D2"].value,"=C2/B2",list(ws.values))

    def test_ratio_single_control(self):
        """对照。相同输入单格复制单价公式。"""
        self.load(*ratio())
        self.copy_right_cell(1,3)
        self.assertEqual(self.saved()["D2"].value,"=C2/B2")

    def test_index_rectangle(self):
        """右覆盖只改备注，不能改写未受影响的二维 INDEX。"""
        f="=INDEX(B2:C3,2,2)"
        a,b=note(f)
        self.load(a,b)
        self.assertEqual(self.w.diff_result.diff_cell_set,{(1,4)})
        self.wins()
        ws=self.saved("left","02-index",book(b))
        self.assertEqual((ws["E2"].value,ws["D2"].value),("new",f))

    def test_countif_product(self):
        """原值为两倍计数，范围拆分后必须保留乘法优先级。"""
        a,b=p.disjoint('=2*COUNTIF(B2:C2,">0")')
        self.load(a,b)
        self.wins()
        expected=book(a)
        expected.active["C2"]='=2*(COUNTIF(B2,">0")+COUNTIF(D2,">0"))'
        ws=self.saved("left","03-countif",expected)
        self.assertIn(ws["C2"].value,(expected.active["C2"].value,'=2*COUNTIF(B2,">0")+2*COUNTIF(D2,">0")'))

    def test_insert_column(self):
        """右键只复制缺失的 New 列，已有 Total 必须继续按 Price 计算。"""
        a,b=column()
        self.load(a,b)
        self.assertEqual(self.w.diff_result.aligned_cols[1].status,"right_only")
        self.select_from_right([(1,1)],self.w._ctx_copy_column)
        ws=self.saved("left","04-insert-column",book(b))
        self.assertEqual(list(ws.values),list(book(b).active.values))

    def test_insert_column_control(self):
        """对照。用右覆盖批量插入同一列，核对原表内 Total。"""
        a,b=column()
        self.load(a,b)
        self.wins()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))

    def test_cross_insert(self):
        """右覆盖在明细中间插入 ID 2，汇总表应继续引用原 ID 3。"""
        a,b=detail()
        self.load(a,b)
        self.wins()
        expected=detail()[1]
        expected.create_sheet("Summary")["A1"]="=Details!B4"
        ws=self.saved("left","05-summary",expected)
        self.assertEqual(list(ws.values),list(expected.active.values))
        self.assertEqual(ws.parent["Summary"]["A1"].value.replace("'",""),"=Details!B4",list(ws.values))

    def test_whole_merge_rows(self):
        """右覆盖新增连续两行，完整包含的纵向合并区应保留。"""
        self.load(*joined_rows())
        self.wins()
        expected=joined_rows()[1]
        ws=self.saved("left","06-merged-rows",expected)
        self.assertEqual(list(ws.values),list(expected.active.values))
        self.assertEqual(str(ws.merged_cells),"B3:B4")

    def delete_data(self,left):
        self.load(left,book([[0]],"Summary"))
        self.w._switch_to_sheet("Data")
        self.wait()
        self.assertEqual(self.w.left_sheet_name,"Data")
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Yes):
            self.w._ctx_delete_whole_sheet()
            self.wait()
        self.save()
        return load_workbook(self.w.left_path)

    def test_delete_name(self):
        """删除 Data 时，不能留下依赖该表的工作簿名称。"""
        a=book([["=NamedValue"]],"Summary")
        a.create_sheet("Data")["A1"]=40
        a.defined_names.add(DefinedName("NamedValue",attr_text="'Data'!$A$1"))
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            self.assertNotIn("Data!",wb.defined_names["NamedValue"].attr_text.replace("'",""),
                             (wb.sheetnames,wb["Summary"]["A1"].value))

    def test_delete_validation(self):
        """删除 Data 时，不能留下指向该表的下拉验证来源。"""
        a=book([["Summary"]],"Summary")
        data=a.create_sheet("Data")
        data["A1"],data["A2"]=10,20
        v=DataValidation(type="list",formula1="'Data'!$A$1:$A$2")
        a.active.add_data_validation(v)
        v.add("C1")
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            for v in wb["Summary"].data_validations.dataValidation:
                self.assertNotIn("Data!",str(v.formula1).replace("'",""),wb.sheetnames)

    def test_delete_suffix(self):
        """引用 OldData 的公式不应误阻止删除 Data。"""
        a=book([["=OldData!A1"]],"Summary")
        a.create_sheet("Data")["A1"]=20
        a.create_sheet("OldData")["A1"]=40
        wb=self.delete_data(a)
        self.assertNotIn("Data",wb.sheetnames)
        self.assertEqual(wb["OldData"]["A1"].value,40)

    def test_delete_quoted_text(self):
        """公式内的字符串常量 Data!A1 没有引用表，不应阻止删除。"""
        a=book([['="Data!A1"']],"Summary")
        a.create_sheet("Data")["A1"]=20
        wb=self.delete_data(a)
        self.assertNotIn("Data",wb.sheetnames)
        self.assertEqual(wb["Summary"]["A1"].value,'="Data!A1"')

    def test_delete_direct(self):
        """对照。确有直接引用时应阻止删除或处理该依赖。"""
        a=book([["=Data!A1"]],"Summary")
        a.create_sheet("Data")["A1"]=20
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            self.assertNotIn("Data!",str(wb["Summary"]["A1"].value).replace("'",""))

    def test_dirty_type(self):
        """注入样式异常，文本 1 变为数字 1 后需标脏或回滚。"""
        self.load([["ID","n"],[1,"1"]],[["ID","n"],[1,1]])
        with patch.object(L,"copy_cell_style",side_effect=ValueError("style failed")) as mock:
            self.copy_right_cell(1,1)
            self.assertTrue(mock.called)
        cell=self.w.left_wb.active["B2"]
        self.assertIn((cell.value,cell.data_type,self.w._dirty["left"]),[("1","s",False),(1,"n",True)])

    def test_insert_failure(self):
        """注入插行前异常，原来的公式不能提前指向不存在的新位置。"""
        self.load(*row())
        self.assertEqual(self.w.diff_result.aligned_rows[2].status,"right_only")
        with patch.object(M,"insert_row_to_other",side_effect=ValueError("insert failed")) as mock:
            self.select_from_right([(2,0)],self.w._ctx_copy_row)
            self.assertTrue(mock.called)
        ws=self.w.left_wb.active
        self.assertEqual((ws["A3"].value,ws["C3"].value),(3,"=B3*2"),list(ws.values))

if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        p.samples=Path(tempfile.mkdtemp(prefix="ExcelMerge-5-samples-"))
        print("samples",p.samples,flush=True)
    unittest.main()
