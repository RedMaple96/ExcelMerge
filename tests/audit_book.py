"""独立工作簿对象、重命名、删除、格式保真及对齐阈值。"""
import sys,unittest,tempfile
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart,Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from PySide6.QtWidgets import QMessageBox
try:
    from .audit_core import base,book,L,M,C,sheet
    from . import audit_gui as gui
except ImportError:  # unittest discover -s tests
    from audit_core import base,book,L,M,C,sheet
    import audit_gui as gui
class Book(unittest.TestCase):
    def test_rich(self):
        a=base()
        a.active['D2']=CellRichText('abc',TextBlock(InlineFont(b=True),'xyz'))
        with tempfile.TemporaryDirectory() as td:
            src,dst=[str(Path(td)/(n+'.xlsx')) for n in ('src','dst')]
            a.save(src)
            self.assertIsInstance(load_workbook(src,rich_text=True).active['D2'].value,CellRichText)
            L.save_workbook(L.load_workbook(src),dst)
            self.assertIsInstance(load_workbook(dst,rich_text=True).active['D2'].value,CellRichText)
    def test_protection(self):
        a,b=base(),base()
        b.active.protection.sheet=True
        b.active['B2'].protection=Protection(locked=False)
        w=M.replace_sheet_in_workbook(sheet(b),a)
        self.assertEqual((bool(w.protection.sheet),w['B2'].protection.locked),(True,False))
    def test_threshold(self):
        for n in (498,499,500,501,1000):
            a=[['ID','x']]+[[i,i] for i in range(n)]
            b=a[:140]+[[2000,1]]+a[140:]
            d=C.compare_sheets(sheet(a),sheet(b))
            self.assertEqual((d.stats['right_only'],d.stats['different'],d.stats['left_only']),(1,0,0))
    def test_bad_key(self):
        a=base()
        b=book([['ID','Price','Tax'],[2,20,2],[1,10,1]],'Details')
        try:d=C.compare_sheets(sheet(a),sheet(b),key_cols=[9])
        except (ValueError,IndexError):return
        self.assertFalse(all(x.left_row==x.right_row for x in d.aligned_rows),'unavailable key silently paired by position')
    def test_rename_chart(self):
        t=gui.Window('test_cancel')
        t.setUpClass()
        t.setUp()
        try:
            a=base()
            summary=a.create_sheet('Report')
            chart=BarChart()
            chart.add_data(Reference(a.active,min_col=2,min_row=2,max_row=3))
            summary.add_chart(chart,'F2')
            t.load(a,base())
            t.rename('Changed','Details')
            t.save()
            w=load_workbook(t.w.left_path)
            self.assertIn('Changed',w.sheetnames)
            self.assertIn('Changed',w['Report']._charts[0].series[0].val.numRef.f)
        finally:t.doCleanups()
    def delete(self,kind):
        t=gui.Window('test_cancel')
        t.setUpClass()
        t.setUp()
        try:
            a=base()
            summary=a.create_sheet('Report')
            if kind=='chart':
                chart=BarChart()
                chart.add_data(Reference(a.active,min_col=2,min_row=2,max_row=3))
                summary.add_chart(chart,'F2')
            else:summary.conditional_formatting.add('B2',FormulaRule(formula=['Details!B2>0']))
            t.load(a,book([['ID'],[1]],'Report'))
            t.w._switch_to_sheet('Details')
            t.wait()
            self.assertEqual(t.w.left_sheet_name,'Details')
            with patch.object(QMessageBox,'question',return_value=QMessageBox.Yes):t.w._delete_whole_sheet('left')
            t.wait()
            self.assertIn('Details',t.w.left_wb.sheetnames)
        finally:t.doCleanups()
    def test_delete_chart(self):self.delete('chart')
    def test_delete_cf(self):self.delete('cf')
if __name__=='__main__':unittest.main()
