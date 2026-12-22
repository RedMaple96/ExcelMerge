"""Qt 离屏操作。所有文件位于临时目录。模拟异常与外部更改仅作用于合成工作簿。"""
from unittest.mock import patch
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from PySide6.QtWidgets import QFileDialog,QMessageBox
from PySide6.QtGui import QCloseEvent
try:
    from .audit_core import base,extra,book,M,L,C,vertical,annotated,refs
    from .test_review_round11 import Gui as G
except ImportError:  # unittest discover -s tests
    from audit_core import base,extra,book,M,L,C,vertical,annotated,refs
    from test_review_round11 import Gui as G
class Window(unittest.TestCase):
    setUpClass=classmethod(G.setUpClass.__func__)
    setUp,close_window,wait=G.setUp,G.close_window,G.wait
    create,pair,open_books=G.create,G.pair,G.open_books
    copy_right_cell,save=G.copy_right_cell,G.save
    select_from_right,rename=G.select_from_right,G.rename
    load,wins,saved,append=G.load,G.wins,G.saved,G.append
    def small(self):
        a,b=base(),base()
        b.active['B2']=88
        b.active['C2']=99
        self.load(a,b)
    def test_append(self):
        self.load(*vertical())
        self.append()
        ws=self.saved()
        self.assertEqual([c.value for c in ws['A']],['ID',1,2,3,4])
    def test_qualified(self):
        a,b=refs()
        a.active['C2']=b.active['D2']='=Details!B2'
        self.load(a,b)
        self.wins()
        self.assertEqual(self.saved()['D2'].value,'=Details!B2')
    def test_metadata(self):
        self.load(annotated(),extra())
        self.append()
        self.assertEqual(str(self.saved().data_validations.dataValidation[0].sqref),'C2:C3')
    def test_sheet(self):
        self.load(base(),annotated())
        with patch.object(QMessageBox,'question',return_value=QMessageBox.Yes):
            self.w._replace_whole_sheet('right')
        self.wait()
        self.assertEqual(len(self.saved()._charts),1)
    def test_save_as_peer(self):
        self.small()
        path=Path(self.w.right_path)
        with patch.object(QFileDialog,'getSaveFileName',return_value=(str(path),'xlsx')):
            self.w.save_as()
        self.assertEqual(load_workbook(path).active['B2'].value,self.w.right_wb.active['B2'].value)
    def test_backup(self):
        self.small()
        self.w._backup_enabled=True
        with patch('src.gui.main_window.datetime',wraps=datetime) as dt:
            dt.now.return_value=datetime(2026,1,1,8,0,0)
            self.copy_right_cell(1,1)
            self.save()
            self.copy_right_cell(1,2)
            self.save()
        print('backup',[list(load_workbook(f).active.values) for f in self.root.glob('*backup*')])
        self.assertEqual(len(list(self.root.glob('*backup*'))),2)
    def test_external_edit(self):
        self.small()
        self.copy_right_cell(1,1)
        path=Path(self.w.left_path)
        disk=load_workbook(path)
        disk.active['B3']=444
        disk.save(path)
        with patch.object(QMessageBox,'question',return_value=QMessageBox.Cancel):
            self.save()
        self.assertEqual(load_workbook(path).active['B3'].value,444)
    def test_failed_cover(self):
        self.small()
        with patch.object(M,'_sync_exclusive_columns',side_effect=ValueError('simulated')):
            self.wins()
        print('failed merge dirty, memory, view',self.w._dirty,self.w.left_wb.active['B2'].value,self.w.left_table.item(1,1).text())
        self.assertEqual(self.w.left_wb.active['B2'].value,10)
    def test_failed_sheet(self):
        self.small()
        with patch.object(M,'copy_sheet_to_workbook',side_effect=ValueError('simulated')),patch.object(QMessageBox,'question',return_value=QMessageBox.Yes):
            self.w._replace_whole_sheet('right')
        self.assertEqual(self.w.left_wb.sheetnames,['Details'])
    def test_failed_compare(self):
        self.small()
        self.w.ignore_cols=[1,2]
        with patch.object(C,'compare_sheets',side_effect=ValueError('simulated')):
            self.w.recompare()
            self.wait()
        self.assertIsNone(self.w.diff_result)
    def test_cancel(self):
        self.small()
        self.copy_right_cell(1,1)
        e=QCloseEvent()
        with patch.object(QMessageBox,'question',return_value=QMessageBox.Cancel):
            self.w.closeEvent(e)
        self.assertFalse(e.isAccepted())
        self.assertTrue(self.w._dirty['left'])
        self.assertEqual(self.w.left_wb.active['B2'].value,88)
    def test_discard(self):
        self.small()
        self.copy_right_cell(1,1)
        with patch.object(QMessageBox,'question',return_value=QMessageBox.Discard):
            self.assertTrue(self.w._check_unsaved_before_switch())
        self.wait()
        self.assertEqual(self.w.left_wb.active['B2'].value,10)
    def test_rapid(self):
        self.small()
        for i in range(12):
            self.w.ignore_cols=[1,2] if i%2 else []
            self.w.recompare()
        self.wait()
        self.assertFalse(self.w.diff_result.has_differences())
    def test_async_fail(self):
        self.small()
        self.copy_right_cell(1,1)
        with patch.object(L,'save_workbook',side_effect=OSError('simulated')):
            self.save('保存左侧')
        self.assertTrue(self.w.isEnabled() and self.w._dirty['left'])
        self.assertEqual(Path(self.w.left_path).read_bytes(),self.inputs[0])
    def test_external_mode(self):
        a=self.create('local',[['ID','a'],[1,10]])
        b=self.create('remote',[['ID','a'],[1,30]])
        out=self.root/'merged.xlsx'
        self.w.load_merge_files(a,b,str(out))
        self.wait()
        self.wins()
        self.save()
        self.assertEqual(load_workbook(out).active['B2'].value,30)
        self.assertEqual(load_workbook(a).active['B2'].value,10)
    def test_corrupt(self):
        self.small()
        path=self.root/'broken.xlsx'
        path.write_bytes(b'bad')
        self.w.load_file('left',str(path))
        self.wait()
        self.assertTrue(self.w.isEnabled())
        self.assertEqual(self.w.left_wb.active['B2'].value,10)
    def test_multi_rows(self):
        a=[['ID','v'],[1,10],[4,40]]
        b=[['ID','v'],[1,10],[2,20],[3,'=B3*2'],[4,40]]
        self.load(a,b)
        self.select_from_right([(2,0),(3,0)],self.w._ctx_copy_row)
        ws=self.saved()
        print('multi rows',list(ws.values))
        self.assertEqual(ws['B4'].value,'=B3*2')
    def test_cell_qualified(self):
        a=book([['ID','Price','Fee','Total'],[1,10,900,0]],'Details')
        b=book([['ID','Fee','Price','Total'],[1,900,10,'=Details!C2*2']],'Details')
        self.load(a,b)
        self.copy_right_cell(1,3)
        self.assertEqual(self.saved()['D2'].value,'=Details!B2*2')
    def test_cell_dependency(self):
        a=book([['ID','Price','Total'],[1,10,0]])
        b=book([['ID','Fee','Price','Total'],[1,900,10,'=B2*2']])
        self.load(a,b)
        self.copy_right_cell(1,3)
        self.assertNotEqual(self.w.left_wb.active['C2'].value,'=B2*2')
    def test_cell_style(self):
        a,b=base(),base()
        from openpyxl.styles import PatternFill
        b.active['B2'].fill=PatternFill('solid',fgColor='FF0000FF')
        self.load(a,b)
        self.copy_right_cell(1,1)
        self.assertEqual(self.saved()['B2'].fill.fgColor.rgb,'FF0000FF')
    def test_delete_references(self):
        a=base()
        a.create_sheet('Report')['A1']='=SUM(Details!B2:B3)'
        self.load(a,base())
        with patch.object(QMessageBox,'question',return_value=QMessageBox.Yes):
            self.w._delete_whole_sheet('left')
        self.wait()
        self.assertIn('Details',self.w.left_wb.sheetnames)
    def test_cancel_replace(self):
        self.small()
        with patch.object(QMessageBox,'question',return_value=QMessageBox.No):
            self.w._replace_whole_sheet('right')
        self.assertFalse(self.w._dirty['left'])
        self.assertEqual(self.w.left_wb.active['B2'].value,10)
    def test_save_as_copy(self):
        self.small()
        self.copy_right_cell(1,1)
        dest=self.root/'different.xlsx'
        with patch.object(QFileDialog,'getSaveFileName',return_value=(str(dest),'xlsx')):
            self.w.save_as()
        self.assertEqual(load_workbook(dest).active['B2'].value,88)
        self.assertTrue(self.w._dirty['left'])
        self.assertEqual(Path(self.w.left_path).read_bytes(),self.inputs[0])

del G
if __name__=='__main__':unittest.main()
