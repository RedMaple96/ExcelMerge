"""窗口操作。--samples 仅在新的空目录生成。"""
import unittest,sys,tempfile
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
try:
    from .audit_core import book,base
    from . import audit_gui as g
except ImportError:
    from audit_core import book,base
    import audit_gui as g
from PySide6.QtWidgets import QDialog
samples=None
def cases():
    return {
    '15-multi':([['ID','v'],[1,10],[4,40]],[['ID','v'],[1,10],[2,20],[3,'=B3*2'],[4,40]]),
    '16-cell':([['ID','Price','Fee','Total'],[1,10,900,0]],[['ID','Fee','Price','Total'],[1,900,10,'=Details!C2*2']]),
    '17-missing':([['ID','Price','Total'],[1,10,0]],[['ID','Fee','Price','Total'],[1,900,10,'=B2*2']]),
    '18-ignore':([['ID','Price','Obsolete','Qty','Fee'],[1,10,999,3,90]],[['ID','Total','Price','Qty','Fee'],[1,30,10,3,999]])}
def check(name):
    t=g.Window('test_cancel')
    t.setUpClass()
    t.setUp()
    try:
        a,b=cases()[name]
        t.load(book(a,'Details'),book(b,'Details'))
        if name=='15-multi':
            t.select_from_right([(2,0),(3,0)],t.w._ctx_copy_row)
        elif name.startswith('1') and name!='18-ignore':
            t.copy_right_cell(1,3)
        else:
            import src.gui.main_window as mw
            seen=[]
            def choose(dlg):
                seen.extend(cb.text() for cb in dlg._ignore_checks)
                dlg._ignore_checks[4].setChecked(True)
                dlg._on_accept()
                return QDialog.Accepted
            with patch.object(mw.ColumnSettingsDialog,'exec',choose):
                t.w.open_column_settings()
            t.wait()
            print('options',seen,'aligned',t.w.diff_result.aligned_cols,'ignored',t.w.ignore_cols,'diff',t.w.diff_result.diff_cell_set)
            t.wins()
        if t.w._dirty['left']:t.save()
        ws=load_workbook(t.w.left_path).active
        print(name,list(ws.values))
        if samples:
            d=samples/name
            d.mkdir()
            for i,side in enumerate(['left','right']):(d/(side+'.xlsx')).write_bytes(t.inputs[i])
            (d/'actual.xlsx').write_bytes(Path(t.w.left_path).read_bytes())
        assert Path(t.w.right_path).read_bytes()==t.inputs[1]
        return {'15-multi':ws['B4'].value=='=B3*2','16-cell':ws['D2'].value=='=Details!B2*2','17-missing':ws['C2'].value!='=B2*2','18-ignore':ws.cell(2,list(ws.values)[0].index('Fee')+1).value==90 if name=='18-ignore' else False}[name]
    finally:t.doCleanups()
if __name__=='__main__':
    if '--samples' in sys.argv:
        samples=Path(__file__).parent/'window-samples'
        samples.mkdir(exist_ok=False)
    results={k:check(k) for k in cases()}
    print(results)
    raise SystemExit(int(not all(results.values())))
