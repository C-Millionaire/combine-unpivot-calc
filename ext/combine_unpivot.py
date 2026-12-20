"""Combine & Unpivot for Calc. MIT licence, see LICENSE. Results always go to a new sheet."""
import os, re, traceback
import uno, unohelper
from com.sun.star.awt.MessageBoxType import INFOBOX, ERRORBOX
from com.sun.star.beans import PropertyValue
from com.sun.star.task import XJobExecutor
from com.sun.star.lang import XServiceInfo
import combine_unpivot_core as core

NAME = 'org.plainsheets.CombineUnpivot'
TITLE = 'Combine & Unpivot'
MAX_CELLS = 3000000
DOCS = ('.ods', '.xlsx', '.xls', '.xlsm', '.ots', '.fods')
TEXTS = ('.csv', '.tsv', '.txt')


class Problem(Exception):
    """A message for the user."""


def props(**kw):
    return tuple(PropertyValue(Name=k, Value=v) for k, v in kw.items())


# ---------- reading ----------
def read_range(doc, rng, stats):
    """Range -> (rows of (value, (format code, locale) or None), rows of shown text for the first filled row)."""
    data = rng.getDataArray()
    if not data:
        return [], []
    formats, cache = doc.getNumberFormats(), {}

    def describe(key):
        if key not in cache:
            p = formats.getByKey(key)
            loc = p.Locale
            code = p.FormatString
            cache[key] = None if code in ('General', 'Standard') else (code, loc.Language, loc.Country, loc.Variant)
        return cache[key]

    ncol, cols = len(data[0]), []
    for c in range(ncol):
        found, todo = {}, [(0, len(data) - 1)]
        while todo:
            top, end = todo.pop()
            part = rng.getCellRangeByPosition(c, top, c, end)
            if top < end and part.getPropertyState('NumberFormat').value == 'AMBIGUOUS_VALUE':
                mid = (top + end) // 2      # mixed formats: look at each half
                todo += [(top, mid), (mid + 1, end)]
                continue
            f = describe(part.NumberFormat)
            if f:
                found.update((r, f) for r in range(top, end + 1))
        cols.append(found)
    rows = []
    for r, line in enumerate(data):
        out = []
        for c, v in enumerate(line):
            if v is None or not isinstance(v, (str, float)):
                stats['errors'] = stats.get('errors', 0) + 1
                v = rng.getCellByPosition(c, r).getString()
            out.append((v, cols[c].get(r) if v != '' else None))
        rows.append(out)
    head = next((r for r, line in enumerate(data) if any(v != '' for v in line)), None)
    shown = [] if head is None else [rng.getCellByPosition(c, head).getString() for c in range(ncol)]
    return rows, shown


def used_range(sheet):
    cur = sheet.createCursor()
    cur.gotoEndOfUsedArea(False)
    a = cur.getRangeAddress()
    if (a.EndColumn + 1) * (a.EndRow + 1) > MAX_CELLS * 4:
        raise Problem('The sheet "%s" is too large for this tool.' % sheet.Name)
    return sheet.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow)


def sheet_table(doc, sheet, label, headers, stats):
    rows, shown = read_range(doc, used_range(sheet), stats)
    trimmed = core.trim(rows)
    if not trimmed:
        return None
    if not headers:
        return label, None, trimmed
    left = next(c for c in range(len(shown)) if any(r[c][0] != '' for r in rows))
    return label, shown[left:left + len(trimmed[0])], trimmed[1:]


def file_tables(ctx, target, path, headers, stats):
    name = os.path.basename(path)
    ext = os.path.splitext(path)[1].lower()
    if ext in TEXTS:
        with open(path, 'rb') as f:
            raw = [r for r in core.read_csv(f.read()) if any(v.strip() for v in r)]
        if not raw:
            return []
        if headers:
            return [(name, raw[0], core.type_columns(raw[1:]))]
        return [(name, None, core.type_columns(raw))]
    desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    # macros off, links not updated
    doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(path), '_blank', 0,
                                       props(Hidden=True, ReadOnly=True, MacroExecutionMode=0, UpdateDocMode=0))
    if doc is None:
        raise Problem('could not be opened')
    try:
        if not doc.supportsService('com.sun.star.sheet.SpreadsheetDocument'):
            raise Problem('is not a spreadsheet')
        a, b = doc.NullDate, target.NullDate
        if (a.Year, a.Month, a.Day) != (b.Year, b.Month, b.Day):
            raise Problem('counts dates from a different start day than this workbook')
        sheets = [doc.Sheets.getByIndex(i) for i in range(doc.Sheets.Count)]
        out = [sheet_table(doc, s, name if len(sheets) == 1 else '%s / %s' % (name, s.Name), headers, stats)
               for s in sheets]
        return [t for t in out if t]
    finally:
        doc.close(True)


# ---------- writing ----------
def write(doc, rows, base, heading):
    width = max(len(r) for r in rows)
    if len(rows) > doc.Sheets.getByIndex(0).Rows.Count or width > doc.Sheets.getByIndex(0).Columns.Count:
        raise Problem('The result has %d rows and %d columns, which is more than a sheet can hold.' % (len(rows), width))
    if len(rows) * width > MAX_CELLS:
        raise Problem('The result would have more than %d cells, which is too much for this tool.' % MAX_CELLS)
    name, n = base, 2
    while doc.Sheets.hasByName(name):
        name, n = '%s %d' % (base, n), n + 1
    undo = doc.getUndoManager()
    undo.enterUndoContext(TITLE)
    doc.lockControllers()
    try:
        doc.Sheets.insertNewByName(name, doc.Sheets.Count)
        sheet = doc.Sheets.getByName(name)
        step = 20000
        for at in range(0, len(rows), step):
            part = tuple(tuple(c[0] for c in r) for r in rows[at:at + step])
            sheet.getCellRangeByPosition(0, at, width - 1, at + len(part) - 1).setDataArray(part)
        formats, keys = doc.getNumberFormats(), {}

        def key(f):
            if f not in keys:
                loc = uno.createUnoStruct('com.sun.star.lang.Locale', f[1], f[2], f[3])
                k = formats.queryKey(f[0], loc, False)
                keys[f] = formats.addNew(f[0], loc) if k == -1 else k
            return keys[f]

        for c in range(width):
            start = 0
            while start < len(rows):
                f, end = rows[start][c][1], start + 1
                while end < len(rows) and rows[end][c][1] == f:
                    end += 1
                if f:
                    sheet.getCellRangeByPosition(c, start, c, end - 1).NumberFormat = key(f)
                start = end
        if heading:
            sheet.getCellRangeByPosition(0, 0, width - 1, 0).CharWeight = 150.0
        sheet.getCellRangeByPosition(0, 0, width - 1, min(len(rows), 2000) - 1).Columns.OptimalWidth = True
        return sheet
    finally:
        doc.unlockControllers()
        undo.leaveUndoContext()


# ---------- the three commands, without dialogs ----------
def finish(doc, rows, base, heading):
    sheet = write(doc, rows, base, heading)
    ctl = doc.getCurrentController()
    if ctl is not None:
        ctl.setActiveSheet(sheet)
    return sheet


def run_combine(ctx, doc, sheets=None, files=None, headers=True, source=True):
    stats, tables, skipped = {}, [], []
    for name in sheets or []:
        t = sheet_table(doc, doc.Sheets.getByName(name), name, headers, stats)
        if t:
            tables.append(t)
        else:
            skipped.append('%s: empty' % name)
    for path in files or []:
        try:
            got = file_tables(ctx, doc, path, headers, stats)
            tables.extend(got)
            if not got:
                skipped.append('%s: empty' % os.path.basename(path))
        except Problem as e:
            skipped.append('%s: %s' % (os.path.basename(path), e))
        except Exception as e:
            skipped.append('%s: could not be read (%s)' % (os.path.basename(path), type(e).__name__))
    if not tables:
        raise Problem('Nothing to combine.' + ('\n\nSkipped:\n' + '\n'.join(skipped[:15]) if skipped else ''))
    rows = core.combine(tables, headers, source)
    if not rows:
        raise Problem('Nothing to combine: only headings were found.')
    sheet = finish(doc, rows, 'Combined', headers or source)
    count = sum(len(t[2]) for t in tables)
    msg = '%d rows from %d %s are now in the new sheet "%s".' % (
        count, len(tables), 'sheets' if len(tables) != 1 else 'sheet', sheet.Name)
    return sheet, msg + notes(stats, skipped)


def notes(stats, skipped=()):
    msg = ''
    if stats.get('errors'):
        msg += '\n\n%d cells with an error were copied as text.' % stats['errors']
    if skipped:
        msg += '\n\nSkipped:\n' + '\n'.join(skipped[:15])
        if len(skipped) > 15:
            msg += '\n... and %d more' % (len(skipped) - 15)
    return msg


def table_range(doc):
    """The selected range, or the table around the cursor."""
    sel = doc.getCurrentSelection()
    if sel is None or not sel.supportsService('com.sun.star.sheet.SheetCellRange'):
        raise Problem('Select one table, or click one cell inside it, and try again.')
    a = sel.getRangeAddress()
    sheet = doc.Sheets.getByIndex(a.Sheet)
    if a.StartColumn == a.EndColumn and a.StartRow == a.EndRow:
        cur = sheet.createCursorByRange(sel)
        cur.collapseToCurrentRegion()
        a = cur.getRangeAddress()
    u = used_range(sheet).getRangeAddress()
    return sheet.getCellRangeByPosition(a.StartColumn, a.StartRow, max(a.StartColumn, min(a.EndColumn, u.EndColumn)),
                                        max(a.StartRow, min(a.EndRow, u.EndRow)))


def run_unpivot(doc, rng, keep=1, heading='Category', value='Value', skip_blank=True):
    stats = {}
    rows = core.trim(read_range(doc, rng, stats)[0])
    if len(rows) < 2 or len(rows[0]) < 2:
        raise Problem('The table needs a heading row, at least one row of data and at least two columns.')
    if not 0 <= keep < len(rows[0]):
        raise Problem('The table has %d columns, so you can keep at most %d.' % (len(rows[0]), len(rows[0]) - 1))
    out = core.unpivot(rows, keep, heading, value, skip_blank)
    sheet = finish(doc, out, 'Unpivoted', True)
    return sheet, '%d rows are now in the new sheet "%s".' % (len(out) - 1, sheet.Name) + notes(stats)


# ---------- dialogs ----------
class Dialog:
    def __init__(self, ctx, parent, width, height):
        self.ctx, self.smgr, self.parent = ctx, ctx.ServiceManager, parent
        self.model = self.smgr.createInstanceWithContext('com.sun.star.awt.UnoControlDialogModel', ctx)
        self.model.Title, self.model.Width, self.model.Height = TITLE, width, height
        self.tab = 0

    def add(self, kind, name, x, y, w, h, **kw):
        m = self.model.createInstance('com.sun.star.awt.UnoControl%sModel' % kind)
        m.PositionX, m.PositionY, m.Width, m.Height = x, y, w, h
        m.Name, m.TabIndex = name, self.tab
        self.tab += 1
        for k, v in kw.items():
            setattr(m, k, v)
        self.model.insertByName(name, m)
        return m

    def buttons(self, label):
        y, w = self.model.Height - 20, self.model.Width
        self.add('Button', 'ok', w - 116, y, 54, 14, Label=label, PushButtonType=1, DefaultButton=True)
        self.add('Button', 'cancel', w - 58, y, 52, 14, Label='Cancel', PushButtonType=2)

    def run(self, prepare=None):
        dlg = self.smgr.createInstanceWithContext('com.sun.star.awt.UnoControlDialog', self.ctx)
        dlg.setModel(self.model)
        toolkit = self.smgr.createInstanceWithContext('com.sun.star.awt.Toolkit', self.ctx)
        dlg.setVisible(False)
        dlg.createPeer(toolkit, self.parent)
        if prepare:
            prepare(dlg)
        size, outer = dlg.getPosSize(), self.parent.getPosSize()
        dlg.setPosSize(max(0, (outer.Width - size.Width) // 2), max(0, (outer.Height - size.Height) // 3), 0, 0, 3)
        try:
            return self.read(dlg) if dlg.execute() == 1 else None
        finally:
            dlg.dispose()

    def read(self, dlg):
        raise NotImplementedError


class SheetsDialog(Dialog):
    def __init__(self, ctx, parent, names, files):
        super().__init__(ctx, parent, 190, 172)
        text = 'Files to combine:' if files else 'Sheets to combine (hold Ctrl to choose several):'
        self.names, self.files = names, files
        self.add('FixedText', 'text', 6, 6, 178, 10, Label=text)
        self.add('ListBox', 'list', 6, 18, 178, 92, MultiSelection=not files, StringItemList=tuple(names), Enabled=True)
        self.add('CheckBox', 'headers', 6, 116, 178, 10, State=1, Label='The first row has ~headings (match columns by heading)')
        self.add('CheckBox', 'source', 6, 130, 178, 10, State=1, Label='Add a column showing where each row came ~from')
        self.buttons('C~ombine')

    def read(self, dlg):
        picked = list(self.names) if self.files else list(dlg.getControl('list').getSelectedItems())
        return picked, dlg.getControl('headers').State == 1, dlg.getControl('source').State == 1


class UnpivotDialog(Dialog):
    def __init__(self, ctx, parent, columns):
        super().__init__(ctx, parent, 200, 112)
        self.add('FixedText', 't1', 6, 8, 130, 10, Label='~Columns to keep, counted from the left:')
        self.add('NumericField', 'keep', 140, 6, 54, 12, Value=1, ValueMin=0, ValueMax=columns - 1, DecimalAccuracy=0,
                 Spin=True, StrictFormat=True)
        self.add('FixedText', 't2', 6, 26, 130, 10, Label='~Name for the old column headings:')
        self.add('Edit', 'heading', 140, 24, 54, 12, Text='Category')
        self.add('FixedText', 't3', 6, 44, 130, 10, Label='Name for the ~values:')
        self.add('Edit', 'value', 140, 42, 54, 12, Text='Value')
        self.add('CheckBox', 'skip', 6, 64, 188, 10, State=1, Label='~Leave out empty cells')
        self.buttons('~Unpivot')

    def read(self, dlg):
        g = dlg.getControl
        return (int(g('keep').getValue()), g('heading').Text.strip() or 'Category', g('value').Text.strip() or 'Value',
                g('skip').State == 1)


class Main(unohelper.Base, XJobExecutor, XServiceInfo):
    def __init__(self, ctx):
        self.ctx = ctx

    def getImplementationName(self): return NAME
    def supportsService(self, n): return n == NAME
    def getSupportedServiceNames(self): return (NAME,)

    def box(self, kind, text):
        toolkit = self.ctx.ServiceManager.createInstanceWithContext('com.sun.star.awt.Toolkit', self.ctx)
        b = toolkit.createMessageBox(self.window, kind, 1, TITLE, text)
        b.execute()
        b.dispose()

    def trigger(self, command):
        desktop = self.ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', self.ctx)
        doc = desktop.getCurrentComponent()
        if doc is None or not doc.supportsService('com.sun.star.sheet.SpreadsheetDocument'):
            return
        self.window = doc.getCurrentController().getFrame().getContainerWindow()
        try:
            if doc.isReadonly():
                raise Problem('This workbook is read-only, so a new sheet cannot be added. Save a copy and try again.')
            if doc.isProtected():
                raise Problem('The sheet structure of this workbook is protected, so a new sheet cannot be added.')
            msg = {'sheets': self.sheets, 'files': self.files, 'unpivot': self.unpivot}[command](doc)
            if msg:
                self.box(INFOBOX, msg)
        except Problem as e:
            self.box(ERRORBOX, str(e))
        except Exception:
            self.box(ERRORBOX, 'Something went wrong, sorry. Your existing sheets were not changed.\n\n'
                     + traceback.format_exc()[-700:])

    def sheets(self, doc):
        names = list(doc.Sheets.ElementNames)

        def select_all(dlg):
            # earlier results are not preselected: combining them again would double the rows
            dlg.getControl('list').selectItemsPos(tuple(
                i for i, n in enumerate(names) if not re.match(r'(Combined|Unpivoted)( \d+)?$', n)), True)
        got = SheetsDialog(self.ctx, self.window, names, False).run(select_all)
        if got is None:
            return None
        if not got[0]:
            raise Problem('No sheets were chosen.')
        return run_combine(self.ctx, doc, sheets=got[0], headers=got[1], source=got[2])[1]

    def files(self, doc):
        fp = self.ctx.ServiceManager.createInstanceWithContext('com.sun.star.ui.dialogs.FilePicker', self.ctx)
        fp.setTitle('Choose the files to combine')
        fp.setMultiSelectionMode(True)
        fp.appendFilter('Spreadsheets and CSV', ';'.join('*' + e for e in DOCS + TEXTS))
        if fp.execute() != 1:
            return None
        urls = fp.getSelectedFiles()
        paths = sorted((uno.fileUrlToSystemPath(u) for u in urls), key=lambda p: os.path.basename(p).casefold())
        if not paths:
            return None
        got = SheetsDialog(self.ctx, self.window, [os.path.basename(p) for p in paths], True).run(
            lambda dlg: dlg.getControl('ok').setFocus())    # after the file picker the keyboard could be left nowhere
        if got is None:
            return None
        return run_combine(self.ctx, doc, files=paths, headers=got[1], source=got[2])[1]

    def unpivot(self, doc):
        rng = table_range(doc)
        n = rng.Columns.Count
        if n < 2 or rng.Rows.Count < 2:
            raise Problem('Select a table with a heading row, or click one cell inside it, and try again.')
        got = UnpivotDialog(self.ctx, self.window, n).run()
        return run_unpivot(doc, rng, *got)[1] if got else None


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(Main, NAME, (NAME,))
