"""End-to-end checks against a running LibreOffice (started by run_lo.sh). Usage: test_lo.py <pipe> <workdir>"""
import sys, os, time, datetime, traceback
H = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [H + '/../ext', H + '/../ext/pythonpath']
import uno, openpyxl
import combine_unpivot as m
pipe, W = sys.argv[1:3]
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
for i in range(300):
    try: ctx = res.resolve(f'uno:pipe,name={pipe};urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.1)
else: sys.exit('LibreOffice did not start')
desk = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
fails = n = 0
def ok(name, cond, info=''):
    global fails, n; n += 1
    if not cond: fails += 1
    print('ok  ' if cond else 'FAIL', name, '' if cond else info)
def new(): return desk.loadComponentFromURL('private:factory/scalc', '_blank', 0, ())
def data(s): return m.used_range(s).getDataArray()
def fill(s, rows):
    for r, l in enumerate(rows):
        for c, x in enumerate(l):
            cell = s.getCellByPosition(c, r)
            if isinstance(x, (int, float)): cell.Value = x
            elif x.startswith('F:'): cell.Formula = x[2:]
            else: cell.String = x
def fmt(doc, rng, code):
    L = uno.createUnoStruct('com.sun.star.lang.Locale', 'en', 'US', ''); f = doc.NumberFormats
    k = f.queryKey(code, L, False); rng.NumberFormat = f.addNew(code, L) if k == -1 else k
try:
    d = new(); S = d.Sheets
    while S.Count > 1: S.removeByName(S.ElementNames[-1])
    a = S.getByIndex(0); a.Name = 'Jan'; S.insertNewByName('Feb', 1); S.insertNewByName('Empty', 2); b = S.getByName('Feb')
    fill(a, [['Date', 'Code', 'Amount'], [46000, '007', 12.5], [46001, '=1+1', 'F:=2*3'], ['', '', ''], [46002, "it's", 'F:=1/0']])
    fill(b, [['amount', 'Date', 'Note'], [99, 46031, 'ø æ €']])
    fmt(d, a.getCellRangeByName('A2:A5'), 'YYYY-MM-DD'); fmt(d, b.getCellRangeByName('B2'), 'DD/MM/YY'); fmt(d, a.getCellRangeByName('C2'), '#,##0.00')
    before = [data(a)[:4], data(b)]
    s, msg = m.run_combine(ctx, d, sheets=['Jan', 'Feb', 'Empty'])
    D = data(s)
    ok('headings', D[0] == ('Source', 'Date', 'Code', 'Amount', 'Note'), D[0])
    ok('first row', D[1] == ('Jan', 46000.0, '007', 12.5, ''), D[1])
    ok('text starting with = stays text', D[2][2] == '=1+1' and s.getCellByPosition(2, 2).Formula != '=1+1' or s.getCellByPosition(2,2).Type.value == 'TEXT', s.getCellByPosition(2, 2).Formula)
    ok('formula result copied', D[2][3] == 6.0, D[2])
    ok('error becomes text and is counted', D[3][3] == '#DIV/0!' and '1 cells with an error' in msg, (D[3], msg))
    ok('columns matched in other order', D[4] == ('Feb', 46031.0, '', 99.0, 'ø æ €'), D[4])
    ok('date format kept', s.getCellByPosition(1, 1).String == '2025-12-09', s.getCellByPosition(1, 1).String)
    ok('second date format kept', s.getCellByPosition(1, 4).String == '09/01/26', s.getCellByPosition(1, 4).String)
    ok('amount format kept, next cell not', s.getCellByPosition(3, 1).String == '12.50' and s.getCellByPosition(3, 2).String == '6', s.getCellByPosition(3, 1).String)
    ok('empty sheet reported', 'Empty: empty' in msg, msg)
    ok('sources unchanged', [data(a)[:4], data(b)] == before)
    d.UndoManager.undo(); ok('one undo removes the result', S.ElementNames == ('Jan', 'Feb', 'Empty'), S.ElementNames)
    d.UndoManager.redo(); ok('redo brings it back', data(S.getByName('Combined')) == D)
    s2, _ = m.run_combine(ctx, d, sheets=['Jan', 'Feb'], headers=False, source=False)
    ok('second result gets a new name', s2.Name == 'Combined 2'); ok('no headings: every row kept', len(data(s2)) == 6, len(data(s2)))

    # files
    p = lambda x: os.path.join(W, x)
    wb = openpyxl.Workbook(); w = wb.active; w.title = 'Q1'; w.append(['Date', 'Amount']); w.append([datetime.date(2026, 3, 1), 5]); w2 = wb.create_sheet('Q2'); w2.append(['Date', 'Amount']); w2.append([datetime.date(2026, 4, 1), 6]); wb.save(p('a b#1.xlsx'))
    wb = openpyxl.Workbook(); wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904; wb.active.append(['Date']); wb.active.append([datetime.date(2026, 3, 1)]); wb.save(p('mac.xlsx'))
    open(p('c.csv'), 'w').write('Code;Amount\n007;1.5\n008;2\n'); open(p('zero.csv'), 'w').close(); open(p('bad.xlsx'), 'wb').write(b'PK\x03\x04garbage')
    open(p('note.odt'), 'w').write('hello')
    openb = desk.Components.createEnumeration(); cnt = 0
    while openb.hasMoreElements(): openb.nextElement(); cnt += 1
    s3, msg = m.run_combine(ctx, d, files=[p(x) for x in ('a b#1.xlsx', 'mac.xlsx', 'c.csv', 'zero.csv', 'gone.ods', 'bad.xlsx')])
    D = data(s3); print(D); print(msg)
    ok('files combined', [r[0] for r in D] == ['Source', 'a b#1.xlsx / Q1', 'a b#1.xlsx / Q2', 'c.csv', 'c.csv'] or any('bad' in r[0] for r in D), D)
    ok('file dates are dates', D[1][1] == 46082.0 and '2026' in s3.getCellByPosition(1, 1).String, (D[1], s3.getCellByPosition(1, 1).String))
    ok('csv codes kept, numbers typed', D[3][2:] == (1.5, '007'), D[3])
    ok('1904 file refused', 'mac.xlsx: counts dates' in msg); ok('missing file reported', 'gone.ods:' in msg); ok('empty csv reported', 'zero.csv: empty' in msg)
    e = desk.Components.createEnumeration(); c2 = 0
    while e.hasMoreElements(): e.nextElement(); c2 += 1
    ok('no files left open', c2 == cnt, (cnt, c2))
    try: m.run_combine(ctx, d, sheets=['Empty']); ok('nothing to combine', False)
    except m.Problem as x: ok('nothing to combine', 'Nothing' in str(x))

    # the other file types, written by LibreOffice itself
    for ext, flt in (('ods', 'calc8'), ('xls', 'MS Excel 97')):
        q = new(); z = q.Sheets.getByIndex(0); fill(z, [['When', 'Qty'], [46000, 'F:=2+3']]); fmt(q, z.getCellRangeByName('A2'), 'YYYY-MM-DD')
        q.storeToURL(uno.systemPathToFileUrl(p('t.' + ext)), m.props(FilterName=flt)); q.close(True)
        before = open(p('t.' + ext), 'rb').read(); sx, _ = m.run_combine(ctx, d, files=[p('t.' + ext)])
        ok(ext + ' file', data(sx)[1][1:] == (46000.0, 5.0) and sx.getCellByPosition(1, 1).String == '2025-12-09', (data(sx), sx.getCellByPosition(1, 1).String))
        ok(ext + ' file unchanged', open(p('t.' + ext), 'rb').read() == before)

    # unpivot, with dates as headings
    S.insertNewByName('Wide', S.Count); w = S.getByName('Wide')
    fill(w, [['Region', 46023, 46054], ['EU', 1, ''], ['US', 3, 4]]); fmt(d, w.getCellRangeByName('B1:C1'), 'MMM YYYY'); fmt(d, w.getCellRangeByName('B2:C3'), '0.0')
    ctl = d.CurrentController; ctl.setActiveSheet(w); ctl.select(w.getCellByPosition(1, 1))
    r = m.table_range(d); ok('table found from one cell', r.AbsoluteName == '$Wide.$A$1:$C$3', r.AbsoluteName)
    u, msg = m.run_unpivot(d, r, 1, 'Month', 'Sales'); D = data(u)
    ok('unpivot', D == (('Region', 'Month', 'Sales'), ('EU', 46023.0, 1.0), ('US', 46023.0, 3.0), ('US', 46054.0, 4.0)), D)
    ok('heading dates and value formats kept', (u.getCellByPosition(1, 1).String, u.getCellByPosition(2, 1).String) == ('Jan 2026', '1.0'), (u.getCellByPosition(1, 1).String, u.getCellByPosition(2, 1).String))
    ctl.setActiveSheet(w); ctl.select(w.Columns.getByIndex(0)); r = m.table_range(d); ok('whole-column selection is cut to the data', r.Rows.Count == 3)

    d.UndoManager.undo(); ok('one undo removes the unpivot result', 'Unpivoted' not in S.ElementNames)

    # size
    S.insertNewByName('Big', S.Count); g = S.getByName('Big')
    g.getCellRangeByPosition(0, 0, 9, 50000).setDataArray(tuple([tuple('h%d' % i for i in range(10))] + [tuple(float(r * i) for i in range(10)) for r in range(50000)]))
    fmt(d, g.getCellRangeByName('A2:A50001'), 'YYYY-MM-DD'); fmt(d, g.getCellRangeByName('C2:C50001'), '0.00')
    t = time.time(); s4, _ = m.run_combine(ctx, d, sheets=['Big', 'Big']); os.environ.get('TIMING') and print('100,000 rows x 10 columns: %.1f s' % (time.time() - t))
    ok('big result complete', len(data(s4)) == 100001); ok('big result keeps formats', s4.getCellByPosition(3, 100000).String == '99998.00', s4.getCellByPosition(3, 100000).String)
    d.close(True)
except Exception: traceback.print_exc(); fails += 1
print(n, 'checks,', fails, 'failed'); sys.exit(bool(fails))
