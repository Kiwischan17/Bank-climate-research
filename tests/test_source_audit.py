import unittest
from scripts.audit_source import key, num, ratio, EXCLUDE

class SourceAuditTests(unittest.TestCase):
    def test_identity(self):
        self.assertEqual(key({'A':'SHBVN (SHB)','B':2020}),('SHBVN',2020))
        self.assertEqual(key({'A':'SHB','B':2020}),('SHB',2020))
        self.assertEqual(key({'A':'VietCapital Bank','B':2020}),('BVB',2020))
        self.assertEqual(len(EXCLUDE),3)
    def test_ambiguous_numbers(self):
        self.assertIsNone(num('923.848'))
        self.assertAlmostEqual(num('1.73%'),.0173)
        self.assertIsNone(ratio(1,0))
    def test_keys(self):
        self.assertEqual(key({'A':'VP Bank (VPB)','B':2013.0}),('VPB',2013))
        self.assertEqual(key({'A':'VPB','B':2013.5}),('VPB',None))

if __name__=='__main__':
    unittest.main()
