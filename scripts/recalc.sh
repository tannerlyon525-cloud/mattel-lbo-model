#!/usr/bin/env bash
# Recalculate the openpyxl-built workbook with LibreOffice headless so cached values exist, then scan for errors.
set -euo pipefail
cd "$(dirname "$0")/.."
tmp=$(mktemp -d)
soffice --headless --calc --convert-to xlsx --outdir "$tmp" model/Mattel_LBO_Model_src.xlsx >/dev/null 2>&1
cp "$tmp/Mattel_LBO_Model_src.xlsx" model/Mattel_LBO_Model.xlsx
python3 - <<'PY'
from openpyxl import load_workbook
v = load_workbook('model/Mattel_LBO_Model.xlsx', data_only=True)
f = load_workbook('model/Mattel_LBO_Model.xlsx')
errs = [(ws.title, c.coordinate, c.value) for ws in v for row in ws.iter_rows() for c in row
        if isinstance(c.value, str) and c.value.startswith('#')]
nform = sum(1 for ws in f for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('='))
print(f'formulas: {nform}, error cells: {len(errs)}', errs[:10])
print('IRR', v['Returns']['C17'].value, 'MOIC', v['Returns']['C18'].value)
assert not errs
PY
