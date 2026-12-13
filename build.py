"""Convert the workbook source (Excel 2003 XML) to native Excel files.

Input : source.xml  (SpreadsheetML 2003, formulas in R1C1)
Output: Fatigue_Assessment_ASME_VIII-2_2025.xlsx  (native, styled)
        Fatigue_Assessment_ASME_VIII-2_2025.xls   (BIFF8, styled, no macros)
"""

import re
import datetime
import xml.etree.ElementTree as ET

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

import xlwt

SS = '{urn:schemas-microsoft-com:office:spreadsheet}'
BASE = 'Fatigue_Assessment_ASME_VIII-2_2025'

CELL_RE = re.compile(
    r"(?:(?P<sheet>'[^']+'!))?R(?P<r>\[-?\d+\]|\d+)?C(?P<c>\[-?\d+\]|\d+)?")


def a(el, name, default=None):
    v = el.get(SS + name)
    if v is None:
        v = el.get(name)
    if v is None:
        return default
    return v


def rgb(c):
    if not c:
        return None
    c = c.strip().lstrip('#')
    if len(c) == 6:
        return 'FF' + c.upper()
    if len(c) == 8:
        return c.upper()
    return None


def part(spec, current):
    """Return (index, absolute) for an R1C1 row or column part."""
    if spec is None:
        return current, False
    if spec.startswith('['):
        return current + int(spec[1:-1]), False
    return int(spec), True


def letters(c, absolute):
    s = ''
    n = c
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return ('$' if absolute else '') + s


def conv_ref(m, row, col):
    sheet = m.group('sheet') or ''
    r, rabs = part(m.group('r'), row)
    c, cabs = part(m.group('c'), col)
    if r < 1 or c < 1:
        return m.group(0)
    return sheet + letters(c, cabs) + ('$' if rabs else '') + str(r)


def conv_formula(f, row, col):
    return CELL_RE.sub(lambda m: conv_ref(m, row, col), f.lstrip('='))


# ----------------------------------------------------------------- styles ---

def parse_styles(root):
    out = {}
    styles = root.find(SS + 'Styles')
    if styles is None:
        return out
    for st in styles.findall(SS + 'Style'):
        sid = a(st, 'ID')
        p = {}
        f = st.find(SS + 'Font')
        if f is not None:
            p['font'] = dict(
                name=a(f, 'FontName') or 'Arial',
                sz=float(a(f, 'Size') or 10),
                b=a(f, 'Bold') in ('1', 'True'),
                i=a(f, 'Italic') in ('1', 'True'),
                color=rgb(a(f, 'Color')))
        it = st.find(SS + 'Interior')
        if it is not None:
            p['fill'] = rgb(a(it, 'Color'))
        nf = st.find(SS + 'NumberFormat')
        if nf is not None:
            p['num'] = a(nf, 'Format')
        al = st.find(SS + 'Alignment')
        if al is not None:
            p['align'] = dict(h=a(al, 'Horizontal'),
                              v=a(al, 'Vertical'),
                              wrap=a(al, 'WrapText') in ('1', 'True'))
        bd = st.find(SS + 'Borders')
        if bd is not None:
            sides = {}
            for b in bd.findall(SS + 'Border'):
                pos = (a(b, 'Position') or '').lower()
                if pos:
                    sides[pos] = dict(weight=a(b, 'Weight') or '1',
                                      col=rgb(a(b, 'Color')) or 'FF000000')
            p['borders'] = sides
        out[sid] = p
    return out


def apply_style(cell, p):
    f = p.get('font')
    if f:
        cell.font = Font(name=f['name'], size=f['sz'], bold=f['b'],
                         italic=f['i'], color=f['color'])
    fill = p.get('fill')
    if fill:
        cell.fill = PatternFill('solid', start_color=fill, end_color=fill)
    nf = p.get('num')
    if nf:
        cell.number_format = nf
    al = p.get('align')
    if al:
        hv = {'center': 'center', 'left': 'left', 'right': 'right'}.get(
            (al.get('h') or '').lower())
        vv = {'top': 'top', 'center': 'center', 'bottom': 'bottom'}.get(
            (al.get('v') or '').lower())
        cell.alignment = Alignment(horizontal=hv, vertical=vv,
                                   wrap_text=bool(al.get('wrap')))
    bd = p.get('borders')
    if bd:
        sides = {}
        for pos, spec in bd.items():
            sides[pos] = Side(style='medium' if spec['weight'] == '2' else 'thin',
                              color=spec['col'])
        cell.border = Border(left=sides.get('left'), right=sides.get('right'),
                             top=sides.get('top'), bottom=sides.get('bottom'))


# --------------------------------------------------------------- read XML ---

def read_workbook(path):
    try:
        root = ET.parse(path).getroot()
    except ET.ParseError as e:
        line, col = e.position
        print('Parse error:', e)
        with open(path, encoding='utf-8') as fh:
            for i, text in enumerate(fh, 1):
                if i == line:
                    text = text.rstrip('\n')
                    print(text)
                    print(' ' * (col - 1) + '^')
        raise
    props = parse_styles(root)
    sheets = []
    for ws_el in root.findall(SS + 'Worksheet'):
        name = a(ws_el, 'Name')
        table = ws_el.find(SS + 'Table')
        cols, rows = [], []
        if table is not None:
            for c in table.findall(SS + 'Column'):
                cols.append((int(a(c, 'Index', '1')), float(a(c, 'Width', '8'))))
            rnum = 0
            for row_el in table.findall(SS + 'Row'):
                rnum += 1
                height = a(row_el, 'Height')
                cells = []
                cnum = 0
                for cell_el in row_el.findall(SS + 'Cell'):
                    ci = a(cell_el, 'Index')
                    cnum = int(ci) if ci else cnum + 1
                    cells.append(dict(
                        col=cnum,
                        style=a(cell_el, 'StyleID'),
                        span=int(a(cell_el, 'MergeAcross', '0')),
                        formula=a(cell_el, 'Formula'),
                        data=cell_el.find(SS + 'Data')))
                rows.append(dict(row=rnum, height=height, cells=cells))
        sheets.append(dict(name=name, cols=cols, rows=rows))
    names = []
    n_el = root.find(SS + 'Names')
    if n_el is not None:
        for nr in n_el.findall(SS + 'NamedRange'):
            ref = (a(nr, 'RefersTo', '') or '').lstrip('=')
            m = re.match(r"^(?P<sh>'[^']+'!)(?P<ref>.+)$", ref)
            if not m:
                continue
            sh, rp = m.group('sh'), m.group('ref')
            if ':' in rp:
                left, right = rp.split(':', 1)
                m1, m2 = CELL_RE.fullmatch(left), CELL_RE.fullmatch(right)
                if not (m1 and m2):
                    continue
                a1 = sh + conv_ref(m1, 1, 1) + ':' + conv_ref(m2, 1, 1)
            else:
                m1 = CELL_RE.fullmatch(rp)
                if not m1:
                    continue
                a1 = sh + conv_ref(m1, 1, 1)
            names.append((a(nr, 'Name'), a1))
    return props, sheets, names


# --------------------------------------------------------------- xlsx ------

def cell_value(formula, data, row, col):
    if formula:
        return conv_formula(formula, row, col)
    if data is None:
        return None
    typ = a(data, 'Type', 'String')
    txt = data.text or ''
    if typ == 'Number':
        return float(txt) if re.search(r'[.Ee]', txt) else int(float(txt))
    if typ == 'Boolean':
        return txt == '1'
    return txt


def build_xlsx(props, sheets, names, path):
    wb = Workbook()
    wb.remove(wb.active)
    for sh in sheets:
        ws = wb.create_sheet(sh['name'])
        for idx, width in sh['cols']:
            ws.column_dimensions[get_column_letter(idx)].width = max(1.0, width / 6.0)
        merges = []
        for row in sh['rows']:
            if row['height']:
                ws.row_dimensions[row['row']].height = float(row['height'])
            for cell in row['cells']:
                target = ws.cell(row=row['row'], column=cell['col'])
                target.value = cell_value(cell['formula'], cell['data'],
                                          row['row'], cell['col'])
                if cell['style'] in props:
                    apply_style(target, props[cell['style']])
                if cell['span']:
                    merges.append((row['row'], cell['col'],
                                   row['row'], cell['col'] + cell['span']))
        for m in merges:
            ws.merge_cells(start_row=m[0], start_column=m[1],
                           end_row=m[2], end_column=m[3])
    for name, ref in names:
        try:
            wb.defined_names.add(DefinedName(name, attr_text=ref))
        except AttributeError:
            wb.defined_names[name] = DefinedName(name, attr_text=ref)
    wb.save(path)


# ---------------------------------------------------------------- xls ------

def build_xls(props, sheets, names, path):
    refmap = dict(names)
    name_re = re.compile(r"(?<![A-Za-z0-9_])(" +
                         "|".join(sorted(map(re.escape, refmap), key=len, reverse=True)) +
                         r")(?![A-Za-z0-9_])") if refmap else None

    wb = xlwt.Workbook(encoding='utf-8')

    pal = ['FFF2CC', 'D9E2F3', '2F5597', '1F3864', 'EDEDED', 'DDEBF7', '595959',
           '404040', 'BFBFBF', 'A6A6A6', '8EA9DB', 'F2F2F2', 'FFFFFF', '000000']
    indices = {}
    for i, hx in enumerate(pal):
        ci = 0x20 + i
        wb.add_palette_colour('fm%02d' % i, ci)
        wb.set_colour_RGB(ci, int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
        indices[hx.upper()] = ci

    cache = {}

    def nearest(hx):
        hx = (hx or 'FFFFFF')[-6:].upper()
        if hx in indices:
            return indices[hx]
        r1, g1, b1 = (int(hx[i:i+2], 16) for i in (0, 2, 4))
        best, bd = 0x08, 10 ** 9
        for h2, ci in indices.items():
            r2, g2, b2 = (int(h2[i:i+2], 16) for i in (0, 2, 4))
            d = (r1-r2)**2 + (g1-g2)**2 + (b1-b2)**2
            if d < bd:
                best, bd = ci, d
        return best

    def style_of(p):
        st = xlwt.XFStyle()
        f = p.get('font')
        if f:
            st.font.name = f['name']
            st.font.height = int(f['sz'] * 20)
            st.font.bold = f['b']
            st.font.italic = f['i']
            if f.get('color'):
                st.font.colour_index = nearest(f['color'][-6:])
        if p.get('fill'):
            pat = xlwt.Pattern()
            pat.pattern = xlwt.Pattern.SOLID_PATTERN
            pat.pattern_fore_colour = nearest(p['fill'][-6:])
            st.pattern = pat
        nf = p.get('num')
        if nf == '0.00':
            st.num_format_str = '0.00'
        elif nf == '0.000':
            st.num_format_str = '0.000'
        elif nf == '0.0000':
            st.num_format_str = '0.0000'
        elif nf and 'E' in nf.upper():
            st.num_format_str = '0.000E+00'
        elif nf == '#,##0':
            st.num_format_str = '#,##0'
        elif nf == '0':
            st.num_format_str = '0'
        al = p.get('align')
        if al:
            if (al.get('h') or '').lower() == 'center':
                st.alignment.horz = xlwt.Alignment.HORZ_CENTER
            elif (al.get('h') or '').lower() == 'right':
                st.alignment.horz = xlwt.Alignment.HORZ_RIGHT
            elif (al.get('h') or '').lower() == 'left':
                st.alignment.horz = xlwt.Alignment.HORZ_LEFT
            if (al.get('v') or '').lower() == 'top':
                st.alignment.vert = xlwt.Alignment.VERT_TOP
            elif (al.get('v') or '').lower() == 'center':
                st.alignment.vert = xlwt.Alignment.VERT_CENTER
            if al.get('wrap'):
                st.alignment.wrap = 1
        bd = p.get('borders')
        if bd:
            for pos, spec in bd.items():
                b = xlwt.Borders.__dict__.get(pos.upper() + '_BORDER')
                if b is None:
                    continue
                setattr(st.borders, pos, b)
                setattr(st.borders, pos + '_colour', nearest(spec['col'][-6:]))
        return st

    def style_id(sid):
        if sid not in cache:
            cache[sid] = style_of(props.get(sid, {}))
        return cache[sid]

    for sh in sheets:
        ws = wb.add_sheet(sh['name'][:31])
        for idx, width in sh['cols']:
            ws.col(idx - 1).width = int(width / 6.0 * 256)
        for row in sh['rows']:
            if row['height']:
                ws.row(row['row'] - 1).height = int(float(row['height']) * 20)
            for cell in row['cells']:
                r, c = row['row'] - 1, cell['col'] - 1
                val = cell_value(None, cell['data'], row['row'], cell['col'])
                if cell['formula']:
                    f = conv_formula(cell['formula'], row['row'], cell['col'])
                    if name_re is not None:
                        f = name_re.sub(lambda m: refmap[m.group(1)], f)
                    ws.write(r, c, xlwt.Formula(f), style_id(cell['style']))
                elif val is not None:
                    ws.write(r, c, val, style_id(cell['style']))
                else:
                    ws.write(r, c, '', style_id(cell['style']))
                if cell['span']:
                    ws.write_merge(r, r, c, c + cell['span'], cell['data'].text
                                    if cell['data'] is not None else '',
                                    style_id(cell['style']))
    wb.save(path)


def main():
    props, sheets, names = read_workbook('source.xml')
    build_xlsx(props, sheets, names, BASE + '.xlsx')
    print('written', BASE + '.xlsx')
    build_xls(props, sheets, names, BASE + '.xls')
    print('written', BASE + '.xls')


if __name__ == '__main__':
    main()
