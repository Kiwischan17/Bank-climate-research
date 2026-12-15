import unittest
from scripts.audit_source import key, num, ratio, EXCLUDE, read
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from openpyxl import Workbook
from xml.etree import ElementTree as ET

class SourceAuditTests(unittest.TestCase):
    def test_identity(self):
        self.assertEqual(key({'A':'SHBVN (SHB)','B':2020}),('SHBVN',2020))
        self.assertEqual(key({'A':'SHB','B':2020}),('SHB',2020))
        self.assertEqual(key({'A':'VietCapital Bank','B':2020}),('BVB',2020))
        self.assertEqual(len(EXCLUDE),4)
        self.assertIn('SHBVN',EXCLUDE)
        self.assertNotIn('SHB',EXCLUDE)
    def test_ambiguous_numbers(self):
        self.assertIsNone(num('923.848'))
        self.assertAlmostEqual(num('1.73%'),.0173)
        self.assertIsNone(ratio(1,0))
    def test_keys(self):
        self.assertEqual(key({'A':'VP Bank (VPB)','B':2013.0}),('VPB',2013))
        self.assertEqual(key({'A':'VPB','B':2013.5}),('VPB',None))

    def test_shared_formula_preserves_cached_values(self):
        ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with TemporaryDirectory() as tmp:
            p=Path(tmp)/'source.xlsx'; q=Path(tmp)/'shared.xlsx'
            wb=Workbook(); ws=wb.active; ws.title='Sheet2'
            ws['J2']='=V2/U2'; ws['J3']='=V3/U3'
            ws['AD2']='=_xlfn.STDEV.S($P$2:$P$12)'
            ws['AD3']='=_xlfn.STDEV.S($P$2:$P$12)'
            wb.save(p)
            with ZipFile(p) as zin, ZipFile(q,'w') as zout:
                for name in zin.namelist():
                    payload=zin.read(name)
                    if name=='xl/worksheets/sheet1.xml':
                        root=ET.fromstring(payload)
                        for c in root.iter(ns+'c'):
                            addr=c.get('r'); f=c.find(ns+'f')
                            if addr not in ('J2','J3','AD2','AD3'): continue
                            f.set('t','shared'); f.set('si','0' if addr.startswith('J') else '1')
                            if addr.endswith('2'): f.set('ref','J2:J3' if addr.startswith('J') else 'AD2:AD3')
                            else: f.text=None
                            c.find(ns+'v').text='0.125' if addr.startswith('J') else '0.03125'
                        payload=ET.tostring(root,encoding='utf-8')
                    zout.writestr(name,payload)
            rows=dict(read(q,'Sheet2'))
            self.assertEqual(rows[2]['J_formula'],'=V2/U2')
            self.assertEqual(rows[3]['J_formula'],'=V3/U3')
            self.assertEqual(rows[3]['AD_formula'],'=STDEV.S($P$2:$P$12)')
            self.assertEqual(rows[3]['J'],0.125)
            self.assertEqual(rows[3]['AD'],0.03125)

if __name__=='__main__':
    unittest.main()
