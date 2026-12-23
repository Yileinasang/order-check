import unittest
import tempfile
from orders import *

class Checks(unittest.TestCase):
    def test_demo(self):
        good,bad=classify(read_rows(BASE/'sample.csv'))
        self.assertEqual((len(good),len(bad)),(480,50))
        self.assertEqual(sorted(r[0] for r in good+bad),list(range(2,532)))
        self.assertEqual(sum('Conflict' in r[-1] for r in bad),10)
        self.assertEqual(sum('Duplicate' in r[-1] for r in bad),25)
    def test_excel_roundtrip(self):
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/'input.xlsx'
            b=Workbook()
            b.active.append(FIELDS)
            b.active.append(['001',date(2026,1,3),'North  Pier','$1,200.70'])
            b.active.append(['001','2026/01/03','North Pier',1200.7])
            b.save(path)
            result=load_workbook(run(path)[0])
            self.assertEqual(result['Accepted']['B2'].value,'001')
            self.assertEqual(result['Accepted']['E2'].value,1200.7)
            self.assertEqual(result['Review']['F2'].value,'Duplicate of row 2')
    def test_literal(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'x.csv'
            p.write_text('Order ID,Date,Customer,Amount\n1,2026-01-01,=1+2,3')
            self.assertEqual(load_workbook(run(p)[0])['Accepted']['D2'].data_type,'s')
    def test_schema(self):
        with self.assertRaises(ValueError):
            classify(iter([['ID']]))
    def test_missing(self):
        self.assertEqual(normalize(['','2025/02/29','','3,4'])[1],
                         ['Missing ID','Missing customer','Invalid date','Invalid amount'])
if __name__=='__main__':
    unittest.main()
