"""第六轮独立回归。在项目副本根目录运行 python3 -B /path/to/round6.py -v。
使用临时合成文件和离屏 Qt，依赖同目录上一至五轮脚本。--samples 保留窗口样本。
公式给出本例推荐写法。其他等价方案要核验引用和结果后再调整断言。
"""
import sys, tempfile, unittest
from pathlib import Path
from unittest.mock import patch
try:
    from . import test_review_round5 as p
except ImportError:  # unittest discover -s tests
    import test_review_round5 as p
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from PySide6.QtWidgets import QMessageBox
book,merge,sheet,L,C,M=p.book,p.merge,p.sheet,p.L,p.C,p.M
disjoint=p.p.disjoint

def rows():
    a=book([["ID","Name"],[1,"one"],[9,"KEEP9"],[3,None]])
    b=book([["ID","Name"],[1,"one"],[2,"joined"],[3,None]])
    b.active.merge_cells("B3:B4")
    return a,b

def cols():
    a=book([["ID","Keep","Name","More"],[1,"KEEP9",None,"end"]])
    b=book([["ID","Extra","Name"],[1,"joined",None]])
    b.active.merge_cells("B2:C2")
    return a,b

def totals():
    return [["ID","v","sum"],[1,10,None],[2,20,None],[3,30,None],[4,90,"=SUM(B2:B4)"]]

def summary():
    a,b=p.detail()
    a["Summary"]["A1"]="=SUM(Details!B2:B3)"
    a["Summary"]["B4"]=900
    return a,b

def added_column():
    return ([["ID","Price"],[2,50],[1,10]],
            [["ID","Price","Total"],[1,10,"=B2*2"],[2,50,"=B3*2"]])

class Core(unittest.TestCase):
    setUp,read=p.Core.setUp,p.Core.read

    def test_merge_order_left(self):
        """左覆盖时，主键重排后合并区不能清空共同记录 ID 1。"""
        a=book([["ID","Name"],[3,None],[1,"one"]])
        ws=self.read(merge(a,rows()[1],"left")).active
        self.assertEqual(dict(list(ws.values)[1:]).get(1),"one",(list(ws.values),str(ws.merged_cells)))

    def test_merge_safe(self):
        """对照。目标不夹杂独有行时，跨行合并区应精确覆盖 ID 2 与 3。"""
        a=book([["ID","Name"],[1,"one"],[3,None]])
        ws=self.read(merge(a,rows()[1])).active
        self.assertEqual((str(ws.merged_cells),list(ws.values)),("B3:B4",list(rows()[1].active.values)))

    def test_merge_complete(self):
        """对照。两个相邻新增列完整覆盖合并区时，应保留横向合并。"""
        a=book([["ID","v"],[1,"old"]])
        b=book([["ID","v","A","B"],[1,"old","joined",None]])
        b.active.merge_cells("C2:D2")
        ws=self.read(merge(a,b)).active
        self.assertEqual(str(ws.merged_cells),"C2:D2")

    def test_delete_end(self):
        """删掉求和区域最后一行，区域还剩两行。"""
        a=sheet(totals())
        M.delete_row(a,3)
        self.assertEqual(self.read(a.worksheet.parent).active["C4"].value,"=SUM(B2:B3)")

    def test_delete_middle(self):
        """对照。删除求和区域内部行后应收缩范围。"""
        a=sheet(totals())
        M.delete_row(a,2)
        self.assertEqual(self.read(a.worksheet.parent).active["C4"].value,"=SUM(B2:B3)")

    def test_delete_first_col(self):
        """删除区域首列，求和仍应覆盖剩余的两列并保留绝对标记。"""
        a=sheet([["ID","A","B","C","sum"],[1,10,20,30,"=SUM($B$2:$D$2)"]])
        M.delete_column(a,1)
        self.assertEqual(self.read(a.worksheet.parent).active["D2"].value,"=SUM($B$2:$C$2)")

    def test_delete_last_col(self):
        """删除求和区域最后一列，仍应覆盖剩余两列。"""
        a=sheet([["ID","A","B","C","sum"],[1,10,20,30,"=SUM(B2:D2)"]])
        M.delete_column(a,3)
        self.assertEqual(self.read(a.worksheet.parent).active["D2"].value,"=SUM(B2:C2)")

    def test_delete_first_cross(self):
        """跨工作表求和的起点被删后，汇总保留其余两条记录。"""
        a=book(totals(),"Details")
        a.create_sheet("Summary")["A1"]="=SUM(Details!B2:B4)"
        M.delete_row(sheet(a),1)
        self.assertEqual(self.read(a)["Summary"]["A1"].value.replace("'",""),"=SUM(Details!B2:B3)")

    def test_delete_single_control(self):
        """对照。直接引用已删除单格时，不能静默指向下一条记录。"""
        a=sheet([["ID","n","v"],[1,1,None],[2,40,"=B2"]])
        M.delete_row(a,1)
        self.assertIn("#REF!",self.read(a.worksheet.parent).active["C2"].value)

    def test_countif_left_factor(self):
        """对照。乘数在 COUNTIF 之前，也应对总和乘 2。"""
        f=self.read(merge(*disjoint('=2*COUNTIF(B2:C2,">0")'))).active["C2"].value
        self.assertIn(f,('=2*(COUNTIF(B2,">0")+COUNTIF(D2,">0"))','=2*COUNTIF(B2,">0")+2*COUNTIF(D2,">0")'))

    def test_countif_quoted(self):
        """重排列时，公式里带有 COUNTIF 字样的文本常量不能被改写。"""
        f='="COUNTIF(B2,C2,1)"'
        self.assertEqual(self.read(merge(*disjoint(f))).active["C2"].value,f)

    def test_countif_fixed(self):
        """分离绝对引用后，COUNTIF 仍需合法参数和绝对引用。"""
        f=self.read(merge(*disjoint('=COUNTIF($B$2:$C$2,">0")'))).active["C2"].value
        expr='COUNTIF($B$2,">0")+COUNTIF($D$2,">0")'
        self.assertIn(f,("="+expr,"=("+expr+")"))

    def test_sum_reversed(self):
        """倒序范围重排后，不能在 SUM 中引入自身。"""
        f=self.read(merge(*disjoint('=SUM(C2:B2)'))).active["C2"].value
        self.assertIn(f,("=SUM(B2,D2)","=SUM(D2,B2)","=B2+D2","=D2+B2"))

    def test_index_fixed(self):
        """常数索引降为单元格引用时，绝对引用仍须固定。"""
        f=self.read(merge(*disjoint("=INDEX($B$2:$C$2,1,2)"))).active["C2"].value
        self.assertIn(f,("=$D$2","=INDEX($D$2,1,1)"))

    def test_index_dynamic(self):
        """INDEX 的位置来自 A2 时，不能把拆开的输入当作多个位置参数。"""
        f=self.read(merge(*disjoint("=INDEX(B2:C2,1,A2)"))).active["C2"].value
        self.assertNotEqual(f,"=INDEX(B2,D2,1,A2)")
        self.assertIn("A2",f)
        self.assertIn("D2",f)

    def test_index_control(self):
        """对照。常数索引且没有绝对标记时应指向第二项 D2。"""
        f=self.read(merge(*disjoint("=INDEX(B2:C2,1,2)"))).active["C2"].value
        self.assertIn(f,("=D2","=INDEX(D2,1,1)"))

    def test_insert_qualified(self):
        """明细表在本表中写明表名的引用也要随插入而移动。"""
        a,b=p.detail()
        a.active["C1"]="Total"
        a.active["C3"]="=Details!B3*2"
        ws=self.read(merge(a,b))["Details"]
        self.assertEqual((ws["A4"].value,ws["C4"].value.replace("'","")),(3,"=Details!B4*2"))

    def test_cross_array(self):
        """新插列后，其他表内依赖该列的数组公式要保留数组类型和输出范围。"""
        a=book([["ID","v"],[1,10],[2,40]],"Details")
        b=book([["ID","New","v"],[1,999,10],[2,888,40]],"Details")
        a.create_sheet("Summary")["A1"]=ArrayFormula(ref="A1:A2",text="=Details!B2:B3*2")
        v=self.read(merge(a,b))["Summary"]["A1"].value
        self.assertEqual((type(v).__name__,getattr(v,"ref",None),getattr(v,"text",v)),
                         ("ArrayFormula","A1:A2","=Details!C2:C3*2"))

    def test_cross_single(self):
        """对照。明细批量插行，简单跨表单格引用继续指向 ID 3。"""
        self.assertEqual(self.read(merge(*p.detail()))["Summary"]["A1"].value.replace("'",""),"=Details!B4")


class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved=p.Gui.load,p.Gui.wins,p.Gui.saved
    delete_data=p.Gui.delete_data

    def test_save_rows(self):
        """右覆盖新增 ID 2，源表合并区不能覆盖目标独有 ID 9 的 KEEP9。"""
        self.load(*rows())
        self.wins()
        expected=book([["ID","Name"],[1,"one"],[2,"joined"],[9,"KEEP9"],[3,None]])
        ws=self.saved("left","01-rows",expected)
        self.assertEqual(dict(list(ws.values)[1:]),dict(list(expected.active.values)[1:]),
                         (list(ws.values),str(ws.merged_cells)))

    def test_save_columns(self):
        """右覆盖新增 Extra 列时，必须保留目标独有 Keep 列的非空值。"""
        self.load(*cols())
        self.wins()
        expected=book([["ID","Extra","Keep","Name","More"],[1,"joined","KEEP9",None,"end"]])
        ws=self.saved("left","02-cols",expected)
        self.assertEqual(dict(zip(*ws.values)),dict(zip(*expected.active.values)),(list(ws.values),str(ws.merged_cells)))

    def test_save_delete_start(self):
        """右侧选择 ID 1 对应空行，删除左侧求和区域第一行。"""
        a=totals()
        b=[a[0],a[2],a[3],[4,90,"=SUM(B2:B3)"]]
        self.load(a,b)
        self.assertEqual(self.w.diff_result.aligned_rows[1].status,"left_only")
        self.select_from_right([(1,0)],self.w._ctx_copy_row)
        ws=self.saved("left","03-delete",book(b))
        self.assertEqual(list(ws.values),list(book(b).active.values))

    def test_save_cross_range(self):
        """明细插行后，汇总每一项都必须留在 Details，不得引用本页的 900。"""
        self.load(*summary())
        self.wins()
        expected=summary()[1]
        ws=expected.create_sheet("Summary")
        ws["A1"]="=SUM(Details!B2,Details!B4)"
        ws["B4"]=900
        saved=self.saved("left","04-cross-range",expected).parent
        f=saved["Summary"]["A1"].value.replace("'","")
        self.assertEqual(saved["Summary"]["B4"].value,900)
        self.assertIn(f,("=SUM(Details!B2,Details!B4)","=SUM(Details!B2:B4)","=Details!B2+Details!B4"))

    def test_save_suffix_product(self):
        """COUNTIF 范围拆分后，后置乘数仍应作用于计数总和。"""
        a,b=disjoint('=COUNTIF(B2:C2,">0")*2')
        self.load(a,b)
        self.wins()
        expected=book(a)
        expected.active["C2"]='=(COUNTIF(B2,">0")+COUNTIF(D2,">0"))*2'
        ws=self.saved("left","05-countif",expected)
        self.assertIn(ws["C2"].value,(expected.active["C2"].value,'=COUNTIF(B2,">0")*2+COUNTIF(D2,">0")*2'))

    def test_save_new_col_formula(self):
        """手动复制新增的公式列，主键顺序不同时公式也应对应本行 ID。"""
        self.load(*added_column())
        self.assertEqual(self.w.diff_result.aligned_cols[2].status,"right_only")
        self.select_from_right([(1,2)],self.w._ctx_copy_column)
        expected=book([["ID","Price","Total"],[2,50,"=B2*2"],[1,10,"=B3*2"]])
        ws=self.saved("left","06-new-formula",expected)
        self.assertEqual(list(ws.values),list(expected.active.values))

    def test_save_new_col_bulk(self):
        """对照。同一新增公式列使用批量右覆盖。"""
        self.load(*added_column())
        self.wins()
        ws=self.saved()
        self.assertEqual(list(ws.values)[1:],[(2,50,"=B2*2"),(1,10,"=B3*2")])

    def test_save_manual_cross(self):
        """手动插行后，其他工作表中简单直接引用也要随记录移动。"""
        self.load(*p.detail())
        self.assertEqual(self.w.diff_result.aligned_rows[2].status,"right_only")
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        wb=self.saved().parent
        self.assertEqual((wb["Details"]["A4"].value,wb["Summary"]["A1"].value.replace("'","")),(3,"=Details!B4"))

    def test_manual_array_insert(self):
        """手动插列，旧数组的输入列、输出范围和对象类型都须保留。"""
        a=book([["ID","Qty","Result"],[1,10,None],[2,20,None]])
        a.active["C2"]=ArrayFormula(ref="C2:C3",text="=B2:B3*2")
        b=book([["ID","New","Qty","Result"],[1,9,10,None],[2,8,20,None]])
        self.load(a,b)
        self.assertEqual(self.w.diff_result.aligned_cols[1].status,"right_only")
        self.select_from_right([(1,1)],self.w._ctx_copy_column)
        v=self.saved()["D2"].value
        self.assertEqual((type(v).__name__,getattr(v,"ref",None),getattr(v,"text",v)),
                         ("ArrayFormula","D2:D3","=C2:C3*2"))

    def test_delete_own_name(self):
        """只有 Data 自身的局部名称引用本页，无其他使用者，删除该页不应被误拦。"""
        a=book([["Summary"]],"Summary")
        d=a.create_sheet("Data")
        d["A1"]=40
        d.defined_names.add(DefinedName("LocalOnly",attr_text="'Data'!$A$1"))
        self.assertNotIn("Data",self.delete_data(a).sheetnames)

    def test_delete_own_validation(self):
        """仅待删除页自己的下拉验证引用本页，不应误拦删除。"""
        a=book([["Summary"]],"Summary")
        d=a.create_sheet("Data")
        d["A1"],d["A2"]=10,20
        v=DataValidation(type="list",formula1="'Data'!$A$1:$A$2")
        d.add_data_validation(v)
        v.add("C1")
        self.assertNotIn("Data",self.delete_data(a).sheetnames)

    def test_delete_other_name(self):
        """对照。其他表正在使用的局部定义名称引用了 Data，应阻止删除或解决依赖。"""
        a=book([["=LocalValue"]],"Summary")
        a.create_sheet("Data")["A1"]=40
        a.active.defined_names.add(DefinedName("LocalValue",attr_text="'Data'!$A$1"))
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            self.assertNotIn("Data!",wb["Summary"].defined_names["LocalValue"].attr_text.replace("'",""))

    def test_delete_qualified_range(self):
        """跨表范围两个端点都写了表名，不能留下指向已删除表的公式。"""
        a=book([["=SUM(Data!A1:Data!A2)"]],"Summary")
        d=a.create_sheet("Data")
        d["A1"],d["A2"]=10,20
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            self.assertNotIn("Data!",str(wb["Summary"]["A1"].value).replace("'",""),wb.sheetnames)

    def test_delete_spill(self):
        """含溢出范围引用的公式，解析失败时也不能直接删掉所依赖的表。"""
        a=book([["=SUM(Data!A1#)"]],"Summary")
        a.create_sheet("Data")["A1"]="=SEQUENCE(3)"
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            self.assertNotIn("Data!",str(wb["Summary"]["A1"].value).replace("'",""),wb.sheetnames)

if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        p.p.samples=Path(tempfile.mkdtemp(prefix="ExcelMerge-6-samples-"))
        print("samples",p.p.samples,flush=True)
    unittest.main()
