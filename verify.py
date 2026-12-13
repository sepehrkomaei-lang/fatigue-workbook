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

print('sample values:')
for t, c, v in values[:25]:
    print('  %s!%s = %s' % (t, c, v))

if bad:
    sys.exit(0)
print('no error cells found')
