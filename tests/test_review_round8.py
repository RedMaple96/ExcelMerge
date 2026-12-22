"""ExcelMerge 第八轮验收。在项目副本根目录运行 python3 -B /path/to/round8.py -v。
请保留同目录的历史脚本。--samples 额外保存六组窗口样本。仅使用合成数据。
部分公式给出可检验的参考写法。采用其他等价写法时应在核验行为后更新相应断言。
"""
import sys,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from PySide6.QtWidgets import QMessageBox
try:
    from . import test_review_round7 as p
    from . import test_review_round4 as round4
    from .block_grid import layout, snapshot
except ImportError:  # unittest discover -s tests
    import test_review_round7 as p
    import test_review_round4 as round4
    from block_grid import layout, snapshot
book,merge,sheet,L,C,M=p.book,p.merge,p.sheet,p.L,p.C,p.M

def added():
    return ([["ID","Price","Qty"],[1,10,3]],
            [["ID","Total","Price","Extra","Qty"],[1,"=C2*E2",10,999,3]])

def note():
    a=book([["ID","n","Note"],[1,10,"old"]],"Details")
    b=book([["ID","n","Note"],[1,10,"new"]],"Details")
    for w in (a,b):
        w.create_sheet("Summary")["A1"]='=IF(Details!B2>0,"COUNTIF(B2,C2,1)","x")'
    return a,b

def comma():
    a,b=p.cross('=COUNTIF(Details!B2:B3,"a,b")')
    a.active["B2"]=a.active["B3"]="a,b"
    b.active["B2"]=b.active["B4"]="a,b"
    b.active["B3"]="new"
    return a,b

def named():
    a,b=p.cross("=CurrentValue")
    a.defined_names.add(DefinedName("CurrentValue",attr_text="'Details'!$B$3"))
    return a,b

def add_dv(wb,ref):
    v=DataValidation(type="list",formula1=ref)
    wb["Summary"].add_data_validation(v)
    v.add("C1")
    return wb

def cleanup_formula(f):
    return f.replace("'","").replace(" ","")

class Core(unittest.TestCase):
    setUp,read=p.Core.setUp,p.Core.read

    def result(self,f):
        return self.read(merge(*p.cross(f)))["Summary"]["A1"].value

    def test_single_block(self):
        """对照。仅新增组成纵向合并区的两行，应保留正确的合并成员。"""
        a,b=layout("row",0,0,"note")
        self.assertEqual(snapshot(self.read(merge(a,b)).active,"row"),snapshot(b.active,"row"))

    def test_single_block_col(self):
        """对照。仅新增组成横向合并区的两列，保留相邻批注。"""
        a,b=layout("col",0,0,"note")
        self.assertEqual(snapshot(self.read(merge(a,b)).active,"col"),snapshot(b.active,"col"))

    def test_block_with_prefix_row(self):
        """合并区前再加两行，原末行有数值，不能丢掉完整纵向合并区。"""
        a,b=layout("row",2,0,"number")
        self.assertEqual(snapshot(self.read(merge(a,b,"left")).active,"row"),snapshot(b.active,"row"))

    def test_block_with_prefix_col(self):
        """横向合并前后都有新增列，必须按最终字段重建合并区。"""
        a,b=layout("col",1,1,"number")
        self.assertEqual(snapshot(self.read(merge(a,b,"left")).active,"col"),snapshot(b.active,"col"))

    def test_dynamic_pick(self):
        """对照。单行 INDEX 的选择字段从 D2 移至 E2。"""
        f=self.read(merge(*p.dynamic())).active["C2"].value
        self.assertEqual(f,"=CHOOSE(E2,B2,D2)")

    def test_formula_note_only(self):
        """布局不变，其他表只包含感叹号和函数名的字符串不能被替换。"""
        a,b=note()
        f='="COUNTIF(B2,C2,1)"&"!"'
        a["Summary"]["A1"]=b["Summary"]["A1"]=f
        self.assertEqual(self.read(merge(a,b))["Summary"]["A1"].value,f)

    def test_quoted_sheet_comma(self):
        """表名带逗号时，不能把表名中的逗号当函数参数分隔符。"""
        a,b=p.cross('=COUNTIF(\'North,East\'!B2:B3,">0")')
        a.active.title=b.active.title="North,East"
        f=self.read(merge(a,b))["Summary"]["A1"].value
        expr='COUNTIF(\'North,East\'!B2,">0")+COUNTIF(\'North,East\'!B4,">0")'
        self.assertIn(f,("="+expr,"=("+expr+")",'=COUNTIF(\'North,East\'!B2:B4,">0")'))

    def test_nested_criterion(self):
        """跨表 COUNTIF 的条件含 MAX，不能变成三个参数。"""
        f=cleanup_formula(self.result("=COUNTIF(Details!B2:B3,MAX(Details!B2:B3))"))
        crit="MAX(Details!B2,Details!B4)"
        expr=f"COUNTIF(Details!B2,{crit})+COUNTIF(Details!B4,{crit})"
        self.assertIn(f,("="+expr,"=("+expr+")","=COUNTIF(Details!B2:B4,MAX(Details!B2:B4))"))

    def test_simple_criterion(self):
        """对照。跨表 COUNTIF 使用简单字符串条件。"""
        f=cleanup_formula(self.result('=COUNTIF(Details!B2:B3,">0")'))
        expr='COUNTIF(Details!B2,">0")+COUNTIF(Details!B4,">0")'
        self.assertIn(f,("="+expr,"=("+expr+")",'=COUNTIF(Details!B2:B4,">0")'))

    def test_countifs(self):
        """跨表 COUNTIFS 的范围与条件要成对，不能有奇数个参数。"""
        f=cleanup_formula(self.result('=COUNTIFS(Details!B2:B3,">0")'))
        expr='COUNTIFS(Details!B2,">0")+COUNTIFS(Details!B4,">0")'
        self.assertIn(f,("="+expr,"=("+expr+")",'=COUNTIFS(Details!B2:B4,">0")'))

    def test_rows_space(self):
        """ROWS 的左括号后有一个空格，插入明细后仍只允许一个区域参数。"""
        f=cleanup_formula(self.result("=ROWS( Details!B2:B3)"))
        self.assertIn(f,("=ROWS(Details!B2:B4)","=ROWS(Details!B2)+ROWS(Details!B4)"))

    def test_rows_plain(self):
        """对照。跨表 ROWS 括号后没有空格。"""
        f=cleanup_formula(self.result("=ROWS(Details!B2:B3)"))
        self.assertIn(f,("=ROWS(Details!B2:B4)","=ROWS(Details!B2)+ROWS(Details!B4)"))

    def test_fixed_index(self):
        """跨表 INDEX 插行后，扩展范围也必须保留绝对标记。"""
        f=cleanup_formula(self.result("=INDEX(Details!$B$2:$B$3,2,1)"))
        self.assertIn(f,("=INDEX(Details!$B$2:$B$4,2,1)","=INDEX(Details!$B$2:$B$4,3,1)","=Details!$B$4"))

    def test_named_bulk(self):
        """对照。批量右覆盖插行后工作簿名称跟随 ID 3。"""
        wb=self.read(merge(*named()))
        self.assertEqual(list(wb.defined_names["CurrentValue"].destinations),[("Details","$B$4")])

    def test_delete_name(self):
        """删除明细前一行后，汇总公式使用的工作簿名称仍须指向 ID 3。"""
        a,b=named()
        M.delete_row(sheet(a),1)
        wb=self.read(a)
        self.assertEqual(list(wb.defined_names["CurrentValue"].destinations),[("Details","$B$2")])

    def test_delete_validation(self):
        """删除明细前一行后，下拉列表来源仍应指向原记录。"""
        a,b=named()
        add_dv(a,"'Details'!$B$3:$B$3")
        M.delete_row(sheet(a),1)
        f=self.read(a)["Summary"].data_validations.dataValidation[0].formula1
        self.assertIn(cleanup_formula(f),("Details!$B$2:$B$2","Details!$B$2"))

    def test_insert_list_range(self):
        """列表验证应引用单一区域，插行后不能写成两个逗号分隔的地址。"""
        a,b=named()
        add_dv(a,"'Details'!$B$2:$B$3")
        f=self.read(merge(a,b))["Summary"].data_validations.dataValidation[0].formula1
        self.assertEqual(cleanup_formula(f),"Details!$B$2:$B$4")


class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved=p.Gui.load,p.Gui.wins,p.Gui.saved
    delete_data=p.Gui.delete_data

    def copy_new(self):
        cols=[i for i,c in enumerate(self.w.diff_result.aligned_cols) if c.status=="right_only"]
        self.assertEqual(len(cols),2)
        self.select_from_right([(1,c) for c in cols],self.w._ctx_copy_column)

    def test_multi_col(self):
        """右键同时复制 Total 与 Extra，Total 要用真实的 Price 和 Qty。"""
        a,b=added()
        self.load(a,b)
        self.copy_new()
        ws=self.saved("left","01-two-columns",book(b))
        self.assertEqual(list(ws.values),list(book(b).active.values))

    def test_multi_bulk(self):
        """对照。同输入用批量右覆盖插入两列。"""
        a,b=added()
        self.load(a,b)
        self.wins()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))

    def test_multi_extra_first(self):
        """对照。额外列在 Total 之前，Price 在两者之后。"""
        a=[["ID","Price"],[1,10]]
        b=[["ID","Extra","Total","Price"],[1,999,"=D2*2",10]]
        self.load(a,b)
        self.copy_new()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))

    def test_multi_total_first(self):
        """两列紧邻并且 Total 在前，公式应指向后面的 Price。"""
        a=[["ID","Price"],[1,10]]
        b=[["ID","Total","Extra","Price"],[1,"=D2*2",999,10]]
        self.load(a,b)
        self.copy_new()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))

    def test_merge_row_note(self):
        """新增三行，后两行合并。不能把 Tail 原有批注并入。"""
        a,b=layout("row",1,0,"note")
        self.load(a,b)
        self.wins()
        ws=self.saved("left","02-rows",b)
        self.assertEqual(snapshot(ws,"row"),snapshot(b.active,"row"))

    def test_merge_col_note(self):
        """新增三列，后两列合并。Tail 原有批注及格式应保留。"""
        a,b=layout("col",1,0,"note")
        self.load(a,b)
        self.wins()
        ws=self.saved("left","03-cols",b)
        self.assertEqual(snapshot(ws,"col"),snapshot(b.active,"col"))

    def test_note_cross_sheet_literal(self):
        """仅同步备注，另一张表的 IF 引号内文字不得改变。"""
        a,b=note()
        self.load(a,b)
        self.assertEqual(self.w.diff_result.diff_cell_set,{(1,2)})
        self.wins()
        wb=self.saved("left","04-literal",b).parent
        self.assertEqual(wb["Details"]["C2"].value,"new")
        self.assertEqual(wb["Summary"]["A1"].value,b["Summary"]["A1"].value)

    def test_countif_comma(self):
        """跨表 COUNTIF 字符串条件本身含逗号，仍需保证合法参数。"""
        a,b=comma()
        self.load(a,b)
        self.wins()
        expected=comma()[1]
        expr='COUNTIF(Details!B2,"a,b")+COUNTIF(Details!B4,"a,b")'
        expected.create_sheet("Summary")["A1"]="="+expr
        ws=self.saved("left","05-comma",expected)
        f=cleanup_formula(ws.parent["Summary"]["A1"].value)
        self.assertIn(f,("="+expr,"=("+expr+")",'=COUNTIF(Details!B2:B4,"a,b")'))

    def test_manual_name(self):
        """右键插入 ID 2 后，工作簿定义名称必须仍指向 ID 3。"""
        a,b=named()
        self.load(a,b)
        self.assertEqual(self.w.diff_result.aligned_rows[2].status,"right_only")
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        expected=named()[1]
        expected.create_sheet("Summary")["A1"]="=CurrentValue"
        expected.defined_names.add(DefinedName("CurrentValue",attr_text="'Details'!$B$4"))
        ws=self.saved("left","06-name",expected)
        self.assertEqual(ws["A4"].value,3)
        self.assertEqual(list(ws.parent.defined_names["CurrentValue"].destinations),[("Details","$B$4")])

    def test_manual_validation(self):
        """手动插行后，验证列表要跟随下移的原数据。"""
        a,b=named()
        add_dv(a,"'Details'!$B$3:$B$3")
        self.load(a,b)
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        ws=self.saved().parent["Summary"]
        self.assertIn(cleanup_formula(ws.data_validations.dataValidation[0].formula1),
                      ("Details!$B$4:$B$4","Details!$B$4"))

    def test_manual_name_col(self):
        """右键插入 Extra 后，定义名称不能改读 Extra 的 900。"""
        a,b=p.add_col()
        a.defined_names.add(DefinedName("UnitPrice",attr_text="'Details'!$B$2"))
        a["Summary"]["A1"]="=UnitPrice"
        self.load(a,b)
        self.select_from_right([(1,1)],self.w._ctx_copy_column)
        ws=self.saved()
        self.assertEqual(list(ws.parent.defined_names["UnitPrice"].destinations),[("Details","$C$2")])

    def test_manual_added_explicit(self):
        """新增列使用显式本表名称时，ID 逆序后也要引用本行。"""
        a=[["ID","Price"],[2,50],[1,10]]
        b=[["ID","Price","Total"],[1,10,"=Data!B2*2"],[2,50,"=Data!B3*2"]]
        self.load(a,b)
        self.select_from_right([(1,2)],self.w._ctx_copy_column)
        ws=self.saved()
        self.assertEqual([cleanup_formula(ws[c].value) for c in ("C2","C3")],["=Data!B2*2","=Data!B3*2"])

    def test_delete_dotted_prefix(self):
        """已引用 Old.Data，删除不同的 Data 不应被误拦。"""
        a=book([["=Old.Data!A1"]],"Summary")
        a.create_sheet("Data")["A1"]=20
        a.create_sheet("Old.Data")["A1"]=40
        self.assertNotIn("Data",self.delete_data(a).sheetnames)

    def test_delete_unicode_control(self):
        """对照。引用 旧Data 的情况下允许删除独立的 Data。"""
        a=book([["=旧Data!A1"]],"Summary")
        a.create_sheet("Data")["A1"]=20
        a.create_sheet("旧Data")["A1"]=40
        self.assertNotIn("Data",self.delete_data(a).sheetnames)

if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        round4.samples=Path(tempfile.mkdtemp(prefix="ExcelMerge-8-samples-"))
        print("samples",round4.samples,flush=True)
    unittest.main()
