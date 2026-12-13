import math
import unittest
from scripts.audit import bank_id, year, number, rolling_z, ratio

class AuditTests(unittest.TestCase):
    def test_aliases(self):
        for name,expected in [("SHBVN (SHB)","SHBVN"),("SHB (SHB)","SHB"),
                              ("Argibank (AGR)","AGRIBANK"),("BVB - Viet Capital Bank  (BVB)","BVB"),
                              ("VP Bank (VPB)","VPB"),("VPBank","VPB"),("Tech (TCB)","TCB")]:
            self.assertEqual(bank_id(name),expected)
        self.assertIsNone(bank_id("unknown"))
    def test_numbers(self):
        self.assertEqual(year(2013.0),2013)
        self.assertIsNone(year(2013.5))
        self.assertIsNone(number(None))
        self.assertAlmostEqual(number("2.5%"),0.025)
        self.assertIsNone(ratio(1,0))
    def test_rolling(self):
        sd,z,lnz=rolling_z(.03,.07,[.01,.02,.03])
        self.assertAlmostEqual(sd,.01)
        self.assertAlmostEqual(z,10)
        self.assertAlmostEqual(lnz,math.log(10))
        self.assertEqual(rolling_z(.03,.07,[None,.02,.03]),(None,None,None))
        self.assertEqual(rolling_z(.03,.07,[.03,.03,.03]),(0,None,None))
        self.assertIsNone(rolling_z(-.10,.01,[-.08,-.09,-.10])[2])

if __name__=="__main__":
    unittest.main()
