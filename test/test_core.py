import sys, os, unittest
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '../ext/pythonpath'))
import combine_unpivot_core as c
v = lambda rows: [[x[0] for x in r] for r in rows]
k = lambda rows: [[(x, None) for x in r] for r in rows]

class T(unittest.TestCase):
    def test_match_by_heading(self):
        r = v(c.combine([('A', ['Name', 'Qty'], k([['x', 1.0]])), ('B', [' qty ', 'Extra', 'NAME'], k([[2.0, 'e', 'y']]))]))
        self.assertEqual(r, [['Source', 'Name', 'Qty', 'Extra'], ['A', 'x', 1.0, ''], ['B', 'y', 2.0, 'e']])
    def test_by_position(self):
        self.assertEqual(v(c.combine([('A', None, k([[1.0]])), ('B', None, k([[2.0, 3.0]]))], False, False)), [[1.0, ''], [2.0, 3.0]])
    def test_repeated_blank_and_source_headings(self):
        r = v(c.combine([('A', ['Source', 'x', 'X', ''], k([['s', 1.0, 2.0, 3.0]]))]))
        self.assertEqual(r[0], ['Source (2)', 'Source', 'x', 'X (2)', 'Column 4']); self.assertEqual(r[1], ['A', 's', 1.0, 2.0, 3.0])
    def test_unpivot(self):
        t = k([['Region', '2008', '2009'], ['EU', 1.0, ''], ['US', 0.0, 4.0]])
        self.assertEqual(v(c.unpivot(t, 1, 'Year', 'N')), [['Region', 'Year', 'N'], ['EU', '2008', 1.0], ['US', '2008', 0.0], ['US', '2009', 4.0]])
        self.assertEqual(len(c.unpivot(t, 1, skip_blank=False)), 5); self.assertEqual(len(c.unpivot(t, 0)), 6)
        self.assertRaises(ValueError, c.unpivot, t, 3)
    def test_trim(self):
        self.assertEqual(v(c.trim(k([['', '', ''], ['', 'a', ''], ['', '', ''], ['', 'b', '']]))), [['a'], ['b']]); self.assertEqual(c.trim([]), [])
    def test_csv(self):
        raw = c.read_csv('id;navn;beløp\n007;"Ås; Vest";1,5\n12;B;2\n'.encode('cp1252'))
        self.assertEqual(raw[1], ['007', 'Ås; Vest', '1,5'])
        self.assertEqual(v(c.type_columns(raw[1:])), [['007', 'Ås; Vest', '1,5'], ['12', 'B', '2']])
        self.assertEqual(v(c.type_columns([['1', ' 2.5 '], ['', '-3']])), [[1.0, 2.5], ['', -3.0]])
        self.assertEqual(c.read_csv('\ufeffa\tb\n1\t2'.encode('utf-8')), [['a', 'b'], ['1', '2']])
        self.assertEqual(c.read_csv('a,b\r\n"x\ny",2'.encode('utf-16')), [['a', 'b'], ['x\ny', '2']])
        self.assertEqual(c.read_csv(b''), []); self.assertEqual(c.type_columns([['12345678901234567']])[0][0][0], '12345678901234567')
unittest.main()
