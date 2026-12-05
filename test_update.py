import unittest
from update_catalogue import numeric, name_score, pack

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


if __name__ == '__main__':
    unittest.main()
