"""Recalculate the workbook with LibreOffice and report any error cells."""

import os
import subprocess
import sys

import openpyxl

BASE = 'Fatigue_Assessment_ASME_VIII-2_2025'
out = 'recalc'

os.makedirs(out, exist_ok=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx',
                '--outdir', out, BASE + '.xlsx'], check=True)

wb = openpyxl.load_workbook(os.path.join(out, BASE + '.xlsx'), data_only=True)

bad = []
values = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith('#'):
                bad.append('%s!%s %s' % (ws.title, cell.coordinate, v))
            elif isinstance(v, (int, float)) and ws.title in (
                    'Input', 'Curve', 'Scr-A', 'Scr-B', 'Analysis', 'Results'):
                values.append((ws.title, cell.coordinate, v))

print('sheets:', ', '.join(ws.title for ws in wb.worksheets))
print('error cells:', len(bad))
for line in bad[:40]:
    print('  ', line)

watch = [
    ('Input', 'C16'), ('Input', 'C17'), ('Input', 'C18'), ('Input', 'C19'),
    ('Input', 'C20'), ('Input', 'C23'), ('Input', 'C24'), ('Input', 'C25'),
    ('Input', 'C37'), ('Input', 'C38'), ('Input', 'C39'), ('Input', 'C43'),
    ('Input', 'C44'), ('Input', 'C45'), ('Input', 'C49'), ('Input', 'C50'),
    ('Input', 'C51'), ('Input', 'C60'), ('Input', 'C61'), ('Input', 'C62'),
    ('Input', 'C63'), ('Input', 'C64'), ('Input', 'C66'),
    ('Curve', 'C9'), ('Curve', 'C11'), ('Curve', 'C12'), ('Curve', 'C13'),
    ('Curve', 'D17'), ('Curve', 'E17'), ('Curve', 'F17'), ('Curve', 'G17'),
    ('Curve', 'C37'), ('Curve', 'C38'), ('Curve', 'C39'),
    ('Curve', 'F43'), ('Curve', 'F44'),
    ('Scr-A', 'E10'), ('Scr-A', 'D14'), ('Scr-A', 'D15'), ('Scr-A', 'D16'),
    ('Scr-A', 'D17'), ('Scr-A', 'D18'), ('Scr-A', 'C24'), ('Scr-A', 'C30'),
    ('Scr-B', 'E14'), ('Scr-B', 'E15'), ('Scr-B', 'E26'), ('Scr-B', 'E27'),
    ('Analysis', 'C24'), ('Analysis', 'C28'), ('Analysis', 'C29'),
    ('Analysis', 'C30'), ('Results', 'E14'), ('Results', 'E15'),
    ('Results', 'E16'),
]
print('watched cells:')
for sheet, addr in watch:
    ws = wb[sheet]
    print('  %s!%s = %r' % (sheet, addr, ws[addr].value))

if bad:
    sys.exit(0)
print('no error cells found')
