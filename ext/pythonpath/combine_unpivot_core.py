"""Pure logic, no LibreOffice calls. A cell is (value, fmt): value is float, str or ''; fmt is any hashable or None."""
import csv, io, re

EMPTY = ('', None)
NUM = re.compile(r'-?(0|[1-9]\d{0,14})(\.\d+)?\Z')


def trim(rows):
    """Drop empty rows and columns around the data, and rows that are empty all the way across."""
    rows = [r for r in rows if any(c[0] != '' for c in r)]
    if not rows:
        return []
    width = max(len(r) for r in rows)
    rows = [list(r) + [EMPTY] * (width - len(r)) for r in rows]
    used = [i for i in range(width) if any(r[i][0] != '' for r in rows)]
    return [r[used[0]:used[-1] + 1] for r in rows]


def header_names(texts):
    """Column names from heading texts: blanks get a name, repeats get a number."""
    out, seen = [], set()
    for i, t in enumerate(texts):
        base = ' '.join(str(t).split()) or 'Column %d' % (i + 1)
        name, n = base, 2
        while name.casefold() in seen:
            name, n = '%s (%d)' % (base, n), n + 1
        seen.add(name.casefold())
        out.append(name)
    return out


def combine(tables, headers=True, source=True):
    """tables: [(source name, heading texts or None, rows)], rows without the heading row if headers is True.
    Columns are matched by heading (case and spacing ignored), otherwise by position."""
    columns, index, body = [], {}, []
    names = []
    for name, texts, rows in tables:
        width = max([len(r) for r in rows] + [len(texts or [])] + [0])
        heads = header_names(list(texts or []) + [''] * (width - len(texts or []))) if headers \
            else ['Column %d' % (i + 1) for i in range(width)]
        names.append((name, heads, rows))
        for h in heads:
            if h.casefold() not in index:
                index[h.casefold()] = len(columns)
                columns.append(h)
    first = []
    if source:
        s, n = 'Source', 2
        while s.casefold() in index:
            s, n = 'Source (%d)' % n, n + 1
        first = [(s, None)]
    for name, heads, rows in names:
        where = [index[h.casefold()] for h in heads]
        for r in rows:
            line = [EMPTY] * len(columns)
            for i, c in enumerate(r):
                line[where[i]] = c
            body.append(([(name, None)] if source else []) + line)
    head = first + [(c, None) for c in columns]
    return [head] + body if headers or source else body


def unpivot(rows, keep=1, heading='Category', value='Value', skip_blank=True):
    """rows[0] is the heading row. The first `keep` columns are repeated, every other column becomes rows."""
    head = rows[0]
    if not 0 <= keep < len(head):
        raise ValueError('keep')
    out = [list(head[:keep]) + [(heading, None), (value, None)]]
    for r in rows[1:]:
        for i in range(keep, len(head)):
            if skip_blank and r[i][0] == '':
                continue
            out.append(list(r[:keep]) + [head[i], r[i]])
    return out


def read_csv(data):
    """bytes -> rows of cells. A column becomes numbers only if every filled cell is a plain number,
    so codes like 00123 and dates keep exactly the text that is in the file."""
    for enc in ('utf-8-sig', 'cp1252', 'latin-1'):
        if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
            enc = 'utf-16'
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    best = (0, ',')
    sample = text[:20000]
    for d in ',;\t|':
        try:
            widths = [len(r) for r in csv.reader(io.StringIO(sample, newline=''), delimiter=d) if r][:50]
        except csv.Error:
            continue
        if widths and widths[0] > 1:
            best = max(best, (widths.count(widths[0]) / len(widths) * 100 + min(widths[0], 50) / 100, d))
    raw = [r for r in csv.reader(io.StringIO(text, newline=''), delimiter=best[1])]
    width = max([len(r) for r in raw] + [0])
    raw = [r + [''] * (width - len(r)) for r in raw]
    return raw


def type_columns(raw):
    """Text rows (without headings) -> cells, turning fully numeric columns into numbers."""
    if not raw:
        return []
    numeric = []
    for i in range(len(raw[0])):
        vals = [r[i].strip() for r in raw if r[i].strip()]
        numeric.append(bool(vals) and all(NUM.match(v) for v in vals))
    return [[((float(v.strip()) if v.strip() else '') if numeric[i] else v, None) for i, v in enumerate(r)] for r in raw]
