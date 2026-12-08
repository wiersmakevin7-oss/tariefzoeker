import unittest
import openpyxl
from test_batch_quotes import load_engine


class VHT2027Test(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.engine = load_engine()
        cls.rows = cls.engine.parse_workbook(cls.engine.VAN_HEUGTEN_WORKBOOK)

    def test_all_prices_match_source(self):
        book = openpyxl.load_workbook(self.engine.VAN_HEUGTEN_WORKBOOK, read_only=True, data_only=True)
        expected = set()
        for country in ('DE','FR'):
            data = list(book[country+' EXPORT'].values)
            for row in data[5:]:
                if not isinstance(row[1],(int,float)) or not isinstance(row[2],(int,float)):
                    continue
                for col, zone in enumerate(data[4]):
                    if col >= 3 and zone is not None and isinstance(row[col],(int,float)) and row[col]>0:
                        expected.add((country,str(zone).zfill(2),float(row[1]),float(row[2]),float(row[col])))
        book.close()
        actual = {(r.country,r.zone,r.max_ldm,r.max_kg,r.base_price) for r in self.rows}
        self.assertEqual(len(self.rows),7600)
        self.assertEqual(actual,expected)

    def test_weight_and_ldm_boundaries(self):
        for country, kg, ldm, expected in [('FR',700,.4,301.69),('FR',701,.4,329.12),('FR',700,.8,378.49),('DE',700,.4,258.91),('DE',701,.4,311.41)]:
            with self.subTest(country=country,kg=kg,ldm=ldm):
                _,rows=self.engine.find_rates(self.rows,country,'01000',kg,ldm,1,0)
                self.assertEqual(rows[0].base_price,expected)

    def test_only_new_vht_is_active(self):
        rows=self.engine.load_default_rate_books(tuple(str(p) for p in self.engine.DEFAULT_WORKBOOKS))
        vht=[r for r in rows if r.carrier=='Van Heugten Transport']
        self.assertEqual({r.source for r in vht},{self.engine.VAN_HEUGTEN_WORKBOOK.name})
        self.assertEqual({r.country for r in vht},{'FR','DE'})
        self.assertTrue(any(r.carrier=='Drost' for r in rows))
        self.assertTrue(any('XPO' in r.carrier for r in rows))
