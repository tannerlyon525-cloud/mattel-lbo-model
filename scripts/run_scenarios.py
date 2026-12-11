"""Re-run the full Excel model under alternative input sets (via LibreOffice headless recalculation)
and record headline outputs. Inputs are changed in a temp copy only; the delivered model keeps base-case inputs."""
import json, subprocess, tempfile, shutil
from pathlib import Path
from openpyxl import load_workbook
ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / 'model/Mattel_LBO_Model_src.xlsx'

def find_row(ws, label):
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 2).value == label:
            return r
    raise KeyError(label)

def run(name, growth=None, margin=None, exit_delta=None):
    tmp = Path(tempfile.mkdtemp())
    wb = load_workbook(SRC)
    a = wb['Assumptions']
    if growth is not None:
        r = find_row(a, 'Revenue growth')
        for j, g in enumerate(growth): a.cell(r, 4 + j).value = g
    if margin is not None:
        r = find_row(a, 'Adj. EBITDA margin')
        for j, m in enumerate(margin): a.cell(r, 4 + j).value = m
    if exit_delta is not None:
        a.cell(find_row(a, 'Exit multiple premium / (discount) vs entry (x)'), 3).value = exit_delta
    f = tmp / 'm.xlsx'; wb.save(f)
    subprocess.run(['soffice', '--headless', '--calc', '--convert-to', 'xlsx', '--outdir', str(tmp / 'o'), str(f)], check=True, capture_output=True, timeout=180)
    v = load_workbook(tmp / 'o/m.xlsx', data_only=True)
    out = {'scenario': name, 'irr': v['Returns']['C17'].value, 'moic': v['Returns']['C18'].value,
           'exit_ebitda': v['Returns']['C5'].value, 'exit_mult': v['Returns']['C6'].value,
           'exit_net_debt_x': v['Debt Schedule']['H33'].value}
    shutil.rmtree(tmp)
    return out

if __name__ == '__main__':
    res = [run('Base'),
           run('Downside: 1% growth, margin flat at LTM 13.7%, exit 1.0x below entry',
               growth=[0.01] * 5, margin=[0.137] * 5, exit_delta=-1.0),
           run('Management-style upside: margin back to FY24 peak 17.5% by FY2031',
               margin=[0.145, 0.155, 0.163, 0.17, 0.175])]
    json.dump(res, open(ROOT / 'model/scenario_results.json', 'w'), indent=1)
    for x in res: print(x)
