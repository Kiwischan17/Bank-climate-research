import sys, unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from build_final import model_rows

class FinalTests(unittest.TestCase):
    def test_common_denominator(self):
        d={'Provision':205,'Assets':32795,'Loans':20178,'lnZ_avg':None,'lnZ_end':None,'lnZ_source':None,'SIZE':10,'LDR':.8,'CG':None,'NPL':.03,'GDPG':.0555,'CPI':.06,'LLP_original':.615277}
        m,r=model_rows({('OCB',2013):d})
        self.assertAlmostEqual(m[0][5],205/32795)
        self.assertAlmostEqual(r[0][4],205/20178)
        self.assertEqual(m[0][3:5],[None,None])
        d['Assets']=None
        self.assertIsNone(model_rows({('OCB',2013):d})[0][0][5])

if __name__=='__main__':unittest.main()
