"""Removes the saved values of the formula cells of an xlsx (and of the cells of array formulas),
so that the workbook, opened, has every formula calculated by the engine that opens it.

    python3 -I strip_values.py in.xlsx out.xlsx
"""
import re
import sys
import zipfile

CELL = re.compile(r'<c\b([^>]*?)(/>|>(.*?)</c>)', re.S)
REF = re.compile(r'\br="([A-Z]+)(\d+)"')


def col_num(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def parse_ref(a):
    m = re.match(r'([A-Z]+)(\d+)', a)
    return int(m.group(2)), col_num(m.group(1))


def split_call(s, i):
    """The arguments of the call whose "(" is at s[i], and the index after its ")"."""
    depth, args, cur, j, q = 0, [], '', i + 1, False
    while j < len(s):
        ch = s[j]
        if q:
            cur += ch
            if ch == '"':
                q = False
        elif ch == '"':
            q = True
            cur += ch
        elif ch in '({':
            depth += 1
            cur += ch
        elif ch in ')}':
            if depth == 0:
                args.append(cur)
                return args, j + 1
            depth -= 1
            cur += ch
        elif ch == ',' and depth == 0:
            args.append(cur)
            cur = ''
        else:
            cur += ch
        j += 1
    raise ValueError('unbalanced')


ROUNDSIG = re.compile(r'(?:_xlfn\.)?ORG\.LIBREOFFICE\.ROUNDSIG\(', re.I)


def fix_formula(f):
    """LibreOffice's export writes the Excel 2021+ functions as com.microsoft.name( instead of
    _xlfn.NAME(; and the checks of the tests use LibreOffice's ROUNDSIG, written here with Excel's
    functions (the same rounding to significant digits)."""
    f = re.sub(r'(?:_xlfn\.)?com\.microsoft\.([a-z0-9.]+)\(', lambda m: '_xlfn.' + m.group(1).upper() + '(', f, flags=re.I)
    while True:
        m = None
        for m2 in ROUNDSIG.finditer(f):
            m = m2  # the last (innermost-first is not needed: arguments are rewritten as text)
        if not m:
            return f
        args, end = split_call(f, m.end() - 1)
        if len(args) != 2:
            return f
        x, n = args
        f = f[:m.start()] + ('_xlfn.LET(_xlpm.rsx,%s,_xlpm.rsn,%s,IF(_xlpm.rsx=0,0,ROUND(_xlpm.rsx,_xlpm.rsn-1-INT(LOG10(ABS(_xlpm.rsx))))))' % (x, n)) + f[end:]


def unesc(s):
    return s.replace('&quot;', '"').replace('&apos;', "'").replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')


def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')


def fix_formulas(xml):
    return re.sub(r'(<f\b[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + esc(fix_formula(unesc(m.group(2)))) + m.group(3), xml)


def strip_sheet(xml):
    xml = fix_formulas(xml)
    # the ranges of array formulas
    areas = []
    for m in re.finditer(r'<f\b[^>]*\bt="array"[^>]*\bref="([A-Z0-9:]+)"', xml):
        ref = m.group(1)
        a, _, b = ref.partition(':')
        r0, c0 = parse_ref(a)
        r1, c1 = parse_ref(b or a)
        areas.append((r0, c0, r1, c1))

    def in_area(r, c):
        return any(r0 <= r <= r1 and c0 <= c <= c1 for r0, c0, r1, c1 in areas)

    def fix(m):
        attrs, body = m.group(1), m.group(3)
        if body is None:
            return m.group(0)
        has_f = '<f' in body
        rm = REF.search(attrs)
        arr = rm is not None and in_area(int(rm.group(2)), col_num(rm.group(1)))
        if not has_f and not arr:
            return m.group(0)
        body = re.sub(r'<v>.*?</v>|<v/>', '', body, flags=re.S)
        attrs = re.sub(r'\s+t="[^"]*"', '', attrs)
        if not body.strip():
            return '<c' + attrs + '/>'
        return '<c' + attrs + '>' + body + '</c>'

    return CELL.sub(fix, xml)


def main(src, dst):
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item.filename)
            if re.match(r'xl/worksheets/sheet\d+\.xml$', item.filename):
                data = strip_sheet(data.decode('utf-8')).encode('utf-8')
            zo.writestr(item, data)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
