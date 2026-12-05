import contextlib
import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path
from update_catalogue import numeric, name_score, pack, execute

class MatchingTests(unittest.TestCase):
    def test_names(self):
        self.assertEqual(name_score('Palak','Palak / Spinach - Natural',{}),100)
        self.assertEqual(name_score('Capsicum Yellow','Yellow Capsicum - Natural',{}),100)
        self.assertGreaterEqual(name_score('Yellow Capsicm','Yellow Capsicum',{}),65)
        self.assertGreaterEqual(name_score('Palakk','Palak',{}),65)
        self.assertLess(name_score('Red Capsicum','Yellow Capsicum',{}),92)
        self.assertLess(name_score('Raw Banana','Banana Flower',{}),92)
        self.assertLess(name_score('Palak','Baby Spinach',{}),92)
    def test_units(self):
        self.assertEqual(pack('0.25','kg'),pack('250','gm'))
        self.assertNotEqual(pack('1','kg'),pack('1','Piece'))
    def test_numbers(self):
        self.assertEqual(numeric('₹1,250.50','price'),1250.5)
        self.assertEqual(numeric('0','quantity'),0)
        for value in ['',None,'-1','NaN','1,2','2 kg']:
            with self.assertRaises(ValueError):numeric(value,'test')

class IntegrationTests(unittest.TestCase):
    def test_duplicate_delivery_and_missing_price(self):
        import re
        root=Path(__file__).parent
        with tempfile.TemporaryDirectory() as td:
            extract=Path(td)/'duplicate.xlsx'
            with zipfile.ZipFile(root/'inputs/Farmer Extract XL.xls') as source,zipfile.ZipFile(extract,'w') as dest:
                for name in source.namelist():
                    data=source.read(name)
                    if name=='xl/worksheets/sheet1.xml':
                        text=data.decode()
                        row=re.search(r'<row\b[^>]*\br="7"[^>]*>.*?</row>',text,re.S).group()
                        duplicate=re.sub(r'r="([A-Z]*)7"',r'r="\g<1>11"',row)
                        text=text.replace('</sheetData>',duplicate+'</sheetData>')
                        text=re.sub(r'<c\b(?=[^>]*\br="I3")[^>]*>.*?</c>','<c r="I3"/>',text,flags=re.S)
                        data=text.encode()
                    dest.writestr(name,data)
            s=execute(root/'inputs/Product Details XL.xls',extract,Path(td)/'result',{})
            self.assertEqual((s['updated'],s['review'],s['unmatched'],s['stock_added']),(1,5,4,2))

    def test_supplied_files_and_repeat_protection(self):
        root=Path(__file__).parent
        with tempfile.TemporaryDirectory() as td:
            out=Path(td)/'result'
            s=execute(root/'inputs/Product Details XL.xls',root/'inputs/Farmer Extract XL.xls',out,{})
            self.assertEqual((s['updated'],s['review'],s['unmatched'],s['stock_added']),(3,2,4,51))
            with self.assertRaisesRegex(ValueError,'already been applied'):
                execute(out/'Updated_Product.xlsx',root/'inputs/Farmer Extract XL.xls',Path(td)/'again',{})
            with self.assertRaisesRegex(ValueError,'empty output'):
                execute(root/'inputs/Product Details XL.xls',root/'inputs/Farmer Extract XL.xls',out,{})

if __name__=='__main__':unittest.main()
