"""Build the Mattel LBO model (live Excel formulas) from SEC-sourced data.
Run: python3 scripts/build_model.py  -> model/Mattel_LBO_Model.xlsx (unrecalculated)
"""
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL

ROOT = Path(__file__).resolve().parents[1]
D = json.load(open(ROOT / 'data/mattel_financials.json'))
PX = json.load(open(ROOT / 'data/MAT_yahoo_chart_1y.json'))['chart']['result'][0]['meta']

# ---------- styles ----------
BLUE = Font(name='Calibri', size=10, color='0000FF')
BLACK = Font(name='Calibri', size=10, color='000000')
GREEN = Font(name='Calibri', size=10, color='008000')
BOLD = Font(name='Calibri', size=10, bold=True)
BOLDBLK = Font(name='Calibri', size=10, bold=True, color='000000')
TITLE = Font(name='Calibri', size=14, bold=True, color='1F3864')
SUB = Font(name='Calibri', size=9, italic=True, color='595959')
HDR_FONT = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
HDR_FILL = PatternFill('solid', fgColor='1F3864')
SEC_FILL = PatternFill('solid', fgColor='D9E1F2')
INPUT_FILL = PatternFill('solid', fgColor='FFF2CC')
OUT_FILL = PatternFill('solid', fgColor='E2EFDA')
THIN = Side(style='thin', color='808080')
TOP = Border(top=THIN)
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
NUM = '#,##0.0_);(#,##0.0);"–"_)'
NUM0 = '#,##0_);(#,##0);"–"_)'
PCT = '0.0%_);(0.0%);"–"_)'
MULT = '0.00"x"'
MULT1 = '0.0"x"'
USD = '$#,##0.00'

wb = Workbook()
REF = {}  # name -> absolute reference 'Sheet'!$C$r


def sheet(name, widths=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 46
    for i, w in (widths or {}).items():
        ws.column_dimensions[i].width = w
    return ws


def title(ws, t, sub):
    ws['B1'] = t; ws['B1'].font = TITLE
    ws['B2'] = sub; ws['B2'].font = SUB


def header(ws, r, labels, start_col=2):
    for i, l in enumerate(labels):
        c = ws.cell(r, start_col + i, l)
        c.font = HDR_FONT; c.fill = HDR_FILL
        c.alignment = Alignment(horizontal='center' if i else 'left')


def section(ws, r, text, ncols=8):
    for c in range(2, 2 + ncols):
        ws.cell(r, c).fill = SEC_FILL
    ws.cell(r, 2, text).font = BOLD


def put(ws, r, c, v, fmt=NUM, kind='f', bold=False):
    cell = ws.cell(r, c, v)
    font = {'i': BLUE, 'f': BLACK, 'l': GREEN}[kind]
    if bold:
        font = Font(name='Calibri', size=10, bold=True, color=font.color)
    cell.font = font
    cell.number_format = fmt
    if kind == 'i':
        cell.fill = INPUT_FILL
    return cell


def absref(ws, r, c):
    return f"'{ws.title}'!${CL(c)}${r}"


def name(n, ws, r, c):
    REF[n] = absref(ws, r, c)


wb.remove(wb.active)

# =====================================================================
# COVER
# =====================================================================
cv = sheet('Cover', {'C': 18, 'D': 60})
title(cv, 'Mattel, Inc. (NASDAQ: MAT) – Illustrative Leveraged Buyout Model',
      'Prepared by Tanner Lyon, UC Berkeley | Educational portfolio project – not investment advice | $ in millions except per share')
r = 4
for k, v in [('Purpose', 'Test whether a sponsor take-private of Mattel at a 30% premium can earn a PE-style return.'),
             ('Historical data', 'SEC EDGAR XBRL companyfacts API (10-K FY2023–FY2025; 10-Q Q3 2026). See Historicals tab.'),
             ('Market data', f"Share price ${PX['regularMarketPrice']:.2f} = MAT close on 11/10/2026 (Yahoo Finance chart API)."),
             ('Projections', 'FY2027E–FY2031E are ASSUMPTIONS (rationale on Assumptions tab), not company guidance.'),
             ('Close / exit', 'Assumed close 12/31/2026 on the 9/30/2026 balance sheet; exit 12/31/2031 (5-year hold).'),
             ('Circularity', 'Interest is calculated on beginning-of-year balances, so the model has no circular references.')]:
    cv.cell(r, 2, k).font = BOLD; cv.cell(r, 3, v).font = BLACK; r += 1
r += 1
cv.cell(r, 2, 'Color legend').font = BOLD; r += 1
put(cv, r, 2, 'Blue = hard-coded input / sourced data', kind='i', fmt='@'); r += 1
put(cv, r, 2, 'Black = formula', fmt='@'); r += 1
put(cv, r, 2, 'Green = link from another tab', kind='l', fmt='@'); r += 1
COVER_OUT_ROW = r + 1
r = COVER_OUT_ROW
cv.cell(r, 2, 'Headline outputs (live links)').font = BOLD
cover_outputs = []  # filled at the end

# =====================================================================
# HISTORICALS
# =====================================================================
hs = sheet('Historicals', {'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 4, 'H': 70})
title(hs, 'Historical Financials – Mattel, Inc.',
      'Source: SEC EDGAR XBRL companyfacts (CIK 0000063276). LTM Sep-26 = FY2025 + 9M 2026 − 9M 2025. $ in millions.')
header(hs, 4, ['($mm, FYE Dec)', 'FY2023A', 'FY2024A', 'FY2025A', 'LTM Sep-26', '', 'XBRL tag / note'])
A = D['annual']; L = D['ltm_sep2026']; B = D['balance']
cols = {'FY2023': 3, 'FY2024': 4, 'FY2025': 5, 'LTM': 6}
HR = {}


def hist_row(r, label, key, tag, ltm=True):
    hs.cell(r, 2, label).font = BLACK
    for fy in ('FY2023', 'FY2024', 'FY2025'):
        put(hs, r, cols[fy], A[fy][key], kind='i')
    if ltm and L.get(key) is not None:
        put(hs, r, 6, L[key], kind='i')
    hs.cell(r, 8, tag).font = SUB
    HR[key] = r


def f_row(r, label, fn, fmt=NUM, cols_=(3, 4, 5, 6), bold=False, note=''):
    hs.cell(r, 2, label).font = BOLD if bold else BLACK
    for c in cols_:
        put(hs, r, c, fn(CL(c)), fmt=fmt, bold=bold)
    if note:
        hs.cell(r, 8, note).font = SUB


section(hs, 5, 'Income statement', 7)
hist_row(6, 'Net sales', 'Revenue', 'RevenueFromContractWithCustomerExcludingAssessedTax')
f_row(7, '  % growth', lambda c: f'=IF({chr(ord(c)-1)}6="","",{c}6/{chr(ord(c)-1)}6-1)' if c != 'C' else '', fmt=PCT, cols_=(4, 5))
hs['F7'] = '=F6/E6-1'; hs['F7'].number_format = PCT; hs['F7'].font = BLACK
hs['H7'] = 'LTM vs FY2025 (approximate growth)'; hs['H7'].font = SUB
hist_row(8, 'Cost of sales', 'COGS', 'CostOfGoodsAndServicesSold')
hist_row(9, 'Gross profit', 'GrossProfit', 'GrossProfit')
f_row(10, '  Gross margin %', lambda c: f'={c}9/{c}6', fmt=PCT)
hist_row(11, 'Advertising and promotion', 'Advertising', 'MarketingAndAdvertisingExpense')
hist_row(12, 'Other selling & administrative', 'OtherSGA', 'OtherSellingGeneralAndAdministrativeExpense')
hist_row(13, 'Operating income (EBIT, reported)', 'EBIT', 'OperatingIncomeLoss')
f_row(14, '  Check: GP − A&P − Other S&A − EBIT', lambda c: f'=ROUND({c}9-{c}11-{c}12-{c}13,1)', note='Should be ~0 (other operating items, if any)')
hist_row(15, 'Depreciation & amortization', 'DA', 'DepreciationDepletionAndAmortization (cash flow statement)')
f_row(16, 'EBITDA (EBIT + D&A)', lambda c: f'={c}13+{c}15', bold=True)
hist_row(17, 'Share-based compensation (non-cash)', 'SBC', 'ShareBasedCompensation (cash flow statement)')
f_row(18, 'Adj. EBITDA (EBITDA + SBC)', lambda c: f'={c}16+{c}17', bold=True,
      note='Sponsor convention: SBC added back (replaced by a management equity pool). No other adjustments made.')
f_row(19, '  Adj. EBITDA margin %', lambda c: f'={c}18/{c}6', fmt=PCT)
hist_row(20, 'Interest expense', 'InterestExpense', 'InterestExpense (FY23) / InterestExpenseNonoperating (FY24+)')
hist_row(21, 'Interest income', 'InterestIncome', 'InvestmentIncomeInterest')
hist_row(22, 'Pre-tax income', 'PreTax', 'IncomeLossFromContinuingOperationsBeforeIncomeTaxes...', ltm=False)
hist_row(23, 'Income tax expense', 'Tax', 'IncomeTaxExpenseBenefit (FY23 incl. valuation-allowance effects)')
hist_row(24, 'Net income', 'NetIncome', 'NetIncomeLoss')
section(hs, 26, 'Cash flow', 7)
hist_row(27, 'Cash flow from operations', 'CFO', 'NetCashProvidedByUsedInOperatingActivities')
hist_row(28, 'Capital expenditures', 'Capex', 'PaymentsToAcquireOtherPropertyPlantAndEquipment')
f_row(29, '  Capex % of sales', lambda c: f'={c}28/{c}6', fmt=PCT)
f_row(30, 'Free cash flow (CFO − capex)', lambda c: f'={c}27-{c}28', bold=True)
f_row(31, '  FCF conversion (% of Adj. EBITDA)', lambda c: f'={c}30/{c}18', fmt=PCT)
hist_row(32, 'Share repurchases', 'Buybacks', 'PaymentsForRepurchaseOfCommonStock')
f_row(33, '  D&A % of sales', lambda c: f'={c}15/{c}6', fmt=PCT)

section(hs, 35, 'Balance sheet (period end; LTM column = 9/30/2026)', 7)
BR = {}
for i, (k, lab, tag) in enumerate([('Cash', 'Cash & equivalents', 'CashAndCashEquivalentsAtCarryingValue'),
                                  ('TotalDebt', 'Total debt (long-term debt, carrying value)', 'LongTermDebt'),
                                  ('AR', 'Accounts receivable, net', 'AccountsReceivableNetCurrent'),
                                  ('Inventory', 'Inventories', 'InventoryNet'),
                                  ('AP', 'Accounts payable', 'AccountsPayableCurrent'),
                                  ('AccruedLiab', 'Accrued liabilities', 'AccruedLiabilitiesCurrent')]):
    r = 36 + i
    hs.cell(r, 2, lab).font = BLACK
    for fy in ('FY2023', 'FY2024', 'FY2025'):
        put(hs, r, cols[fy], A[fy][k], kind='i')
    put(hs, r, 6, B[k], kind='i')
    hs.cell(r, 8, tag).font = SUB
    BR[k] = r
f_row(42, 'Trade working capital (AR + Inv − AP − Accrued)', lambda c: f'={c}38+{c}39-{c}40-{c}41', bold=True)
f_row(43, '  % of sales (Sep-26 is seasonal peak)', lambda c: f'={c}42/{c}6', fmt=PCT)
f_row(44, 'Net debt', lambda c: f'={c}37-{c}36', bold=True)
f_row(45, '  Net debt / Adj. EBITDA', lambda c: f'={c}44/{c}18', fmt=MULT)

section(hs, 47, 'Share data', 7)
hs.cell(48, 2, 'Basic shares outstanding (mm), 10/26/2026').font = BLACK
put(hs, 48, 6, B['SharesOutstanding_mm'], kind='i')
hs.cell(48, 8, D['sources']['SharesOutstanding']).font = SUB
hs.cell(49, 2, 'Dilutive securities (mm), FY2025 treasury method').font = BLACK
put(hs, 49, 6, B['DilutiveShares_FY2025_mm'], kind='i', fmt='0.000')
hs.cell(49, 8, 'IncrementalCommonSharesAttributableToShareBasedPaymentArrangements (FY2025; proxy)').font = SUB
hs.cell(51, 2, 'Filing accession numbers').font = BOLD
srcs = sorted({v for v in D['sources'].values()})
for i, s in enumerate(srcs):
    hs.cell(52 + i, 2, s).font = SUB
hs.freeze_panes = 'C5'

# =====================================================================
# ASSUMPTIONS
# =====================================================================
asm = sheet('Assumptions', {'C': 12, 'D': 11, 'E': 11, 'F': 11, 'G': 11, 'H': 11, 'I': 80})
title(asm, 'Transaction & Operating Assumptions',
      'Blue cells are inputs. All forward-looking figures are illustrative assumptions, not company guidance.')
header(asm, 4, ['Transaction', 'Value', '', '', '', '', '', 'Source / rationale'])
rows = [
    ('price', 'Current share price ($)', PX['regularMarketPrice'], USD, 'i', 'MAT close 11/10/2026, Yahoo Finance chart API (30-day avg ≈ $16.09)'),
    ('hi52', '52-week high ($)', PX['fiftyTwoWeekHigh'], USD, 'i', 'Yahoo Finance; offer sits below this – shareholder-approval risk'),
    ('prem', 'Offer premium to current price', 0.30, PCT, 'i', 'Typical US take-private premium 25–40%; 30% chosen as mid-point'),
    ('offer', 'Offer price per share ($)', '=C5*(1+C7)', USD, 'f', ''),
    ('basic', 'Basic shares outstanding (mm)', "=Historicals!$F$48", '#,##0.0', 'l', '10-Q cover page'),
    ('dil', 'Dilutive securities (mm)', "=Historicals!$F$49", '#,##0.000', 'l', 'FY2025 treasury-method increment (approximation)'),
    ('fdso', 'Fully diluted shares (mm)', '=C9+C10', '#,##0.0', 'f', ''),
    ('eqp', 'Equity purchase price', '=C8*C11', NUM, 'f', ''),
    ('debt0', 'Plus: existing debt (refinanced)', "=Historicals!$F$37", NUM, 'l', '9/30/2026 balance sheet; assumed repaid at par at close'),
    ('cash0', 'Less: existing cash', "=Historicals!$F$36", NUM, 'l', '9/30/2026 balance sheet (seasonal low point – conservative)'),
    ('ev', 'Entry enterprise value', '=C12+C13-C14', NUM, 'f', ''),
    ('ebitda0', 'LTM Sep-26 Adj. EBITDA', "=Historicals!$F$18", NUM, 'l', 'EBIT + D&A + SBC, from SEC filings'),
    ('entry', 'Entry EV / LTM Adj. EBITDA', '=C15/C16', MULT, 'f', ''),
    ('curev', 'Memo: current EV at market (unaffected)', '=C5*C11+C13-C14', NUM, 'f', ''),
    ('curmult', 'Memo: current EV / LTM Adj. EBITDA', '=C18/C16', MULT, 'f', ''),
]
r = 5
for key, lab, v, fmt, k, note in rows:
    asm.cell(r, 2, lab).font = BLACK
    put(asm, r, 3, v, fmt=fmt, kind=k, bold=key in ('ev', 'entry'))
    asm.cell(r, 9, note).font = SUB
    name(key, asm, r, 3); r += 1
assert REF['entry'].endswith('$C$17')
r += 1
header(asm, r, ['Financing', 'Value', '', '', '', '', '', 'Source / rationale']); r += 1
fin = [
    ('tlx', 'Term Loan B (x LTM Adj. EBITDA)', 3.0, MULT1, 'Senior secured TLB; prepayable, swept'),
    ('tlr', 'Term Loan B all-in cash interest rate', 0.0725, '0.00%', 'Assumed SOFR + ~350 bps for a single-B consumer credit; fixed for simplicity'),
    ('amort', 'TLB mandatory amortization (% of original / yr)', 0.01, PCT, 'Market-standard 1% per annum'),
    ('sweep', 'Excess cash flow sweep to TLB', 1.00, PCT, '100% of cash above minimum used to prepay TLB'),
    ('nx', 'Senior unsecured notes (x LTM Adj. EBITDA)', 2.0, MULT1, '8-yr bullet; non-call through exit (no prepayment)'),
    ('nr', 'Senior notes coupon', 0.0800, '0.00%', 'Assumed high-yield unsecured coupon (B/CCC-area)'),
    ('finfee', 'Financing fees (% of new debt)', 0.0225, '0.00%', 'Underwriting / OID; funded at close (not amortized for tax – simplification)'),
    ('advfee', 'M&A advisory & other transaction costs (% of EV)', 0.0125, '0.00%', 'Advisory, legal, accounting'),
    ('mincash', 'Minimum cash balance', 300.0, NUM, 'Seasonal toy working capital; ABL revolver assumed undrawn at close (not modeled)'),
    ('cashr', 'Interest income on cash', 0.030, '0.00%', 'Assumed money-market yield'),
]
for key, lab, v, fmt, note in fin:
    asm.cell(r, 2, lab).font = BLACK
    put(asm, r, 3, v, fmt=fmt, kind='i')
    asm.cell(r, 9, note).font = SUB
    name(key, asm, r, 3); r += 1
asm.cell(r, 2, 'Total leverage (x LTM Adj. EBITDA)').font = BOLD
put(asm, r, 3, f"={REF['tlx']}+{REF['nx']}", fmt=MULT, bold=True); name('totx', asm, r, 3); r += 1
asm.cell(r, 2, 'Total new debt ($mm)').font = BLACK
put(asm, r, 3, f"={REF['totx']}*{REF['ebitda0']}", fmt=NUM); name('newdebt', asm, r, 3); r += 2

header(asm, r, ['Operating assumptions', 'LTM Sep-26', 'FY2027E', 'FY2028E', 'FY2029E', 'FY2030E', 'FY2031E', 'Rationale']); r += 1
OP = {}
ops = [
    ('g', 'Revenue growth', [None, 0.020, 0.025, 0.030, 0.030, 0.030], PCT,
     'FY23–25 sales were flat (~$5.4bn); LTM +4%. Assume low-single-digit growth from IP/film tie-ins & pricing – no heroics.'),
    ('m', 'Adj. EBITDA margin', [None, 0.140, 0.1475, 0.155, 0.160, 0.165], PCT,
     'LTM 13.7% (tariff & A&P pressure) vs 17.5% FY24 peak. Partial recovery via cost program & sourcing; stays below FY24 peak.'),
    ('da', 'D&A (% of sales)', [None, 0.032, 0.032, 0.032, 0.032, 0.032], PCT, 'In line with 3.1–3.3% FY23–LTM history.'),
    ('capex', 'Capex (% of sales)', [None, 0.025, 0.025, 0.025, 0.025, 0.025], PCT, 'FY23–LTM range 1.6–2.9%; 2.5% ≈ tooling/molds maintenance level.'),
    ('nwc', 'Trade working capital (% of sales)', [0.045, 0.045, 0.045, 0.045, 0.045, 0.045], PCT,
     'FY23–25 year-end average ≈ 4–5% of sales; held flat, so ΔNWC scales with growth only.'),
]
for key, lab, vals, fmt, note in ops:
    asm.cell(r, 2, lab).font = BLACK
    for j, v in enumerate(vals):
        if v is not None:
            put(asm, r, 3 + j, v, fmt=fmt, kind='i')
    asm.cell(r, 9, note).font = SUB
    OP[key] = r; r += 1
asm.cell(r, 2, 'Cash tax rate (on EBIT − net interest)').font = BLACK
put(asm, r, 3, 0.23, fmt=PCT, kind='i'); name('tax', asm, r, 3)
asm.cell(r, 9, '21% federal + state/foreign blend. Ignores 163(j) interest cap & SBC deductibility (simplification).').font = SUB
r += 2
header(asm, r, ['Exit', 'Value', '', '', '', '', '', 'Rationale']); r += 1
asm.cell(r, 2, 'Exit multiple premium / (discount) vs entry (x)').font = BLACK
put(asm, r, 3, 0.0, fmt=MULT, kind='i'); name('exitdelta', asm, r, 3)
asm.cell(r, 9, 'Base case: exit at the entry multiple – no multiple-expansion credit.').font = SUB; r += 1
asm.cell(r, 2, 'Exit EV / Adj. EBITDA').font = BOLD
put(asm, r, 3, f"={REF['entry']}+{REF['exitdelta']}", fmt=MULT, bold=True); name('exit', asm, r, 3); r += 1
asm.cell(r, 2, 'Holding period (years) – exit 12/31/2031').font = BLACK
put(asm, r, 3, 5, fmt='0', kind='i'); name('hold', asm, r, 3)
asm.cell(r, 9, 'Fixed at 5 by model structure (cash flows on Returns tab).').font = SUB; r += 1
asm.cell(r, 2, 'Sensitivity table step (x)').font = BLACK
put(asm, r, 3, 0.5, fmt=MULT, kind='i'); name('step', asm, r, 3); r += 1
asm.freeze_panes = 'C5'

# =====================================================================
# SOURCES & USES
# =====================================================================
su = sheet('Sources & Uses', {'C': 12, 'D': 10, 'E': 12, 'F': 4, 'G': 40, 'H': 12, 'I': 10})
title(su, 'Sources & Uses of Funds (close 12/31/2026)', '$ in millions')
header(su, 4, ['Sources', '$mm', '% total', 'x EBITDA', '', 'Uses', '$mm', '% total'])
src = [('Term Loan B', f"={REF['tlx']}*{REF['ebitda0']}", 'tl0'),
       ('Senior unsecured notes', f"={REF['nx']}*{REF['ebitda0']}", 'notes0'),
       ('Existing cash on balance sheet', f"={REF['cash0']}", 'cashsrc'),
       ('Sponsor equity (plug)', '=H11-SUM(C5:C7)', 'equity0')]
for i, (lab, f, key) in enumerate(src):
    rr = 5 + i
    su.cell(rr, 2, lab).font = BOLD if key == 'equity0' else BLACK
    put(su, rr, 3, f, kind='l' if key == 'cashsrc' else 'f', bold=key == 'equity0')
    put(su, rr, 4, f'=C{rr}/$C$11', fmt=PCT)
    put(su, rr, 5, f"=C{rr}/{REF['ebitda0']}", fmt=MULT)
    name(key, su, rr, 3)
uses = [('Purchase of equity', f"={REF['eqp']}", 'l'),
        ('Refinance existing debt', f"={REF['debt0']}", 'l'),
        ('M&A advisory & transaction costs', f"={REF['advfee']}*{REF['ev']}", 'f'),
        ('Financing fees', f"={REF['finfee']}*(C5+C6)", 'f'),
        ('Cash to balance sheet (minimum cash)', f"={REF['mincash']}", 'l')]
for i, (lab, f, k) in enumerate(uses):
    rr = 5 + i
    su.cell(rr, 7, lab).font = BLACK
    put(su, rr, 8, f, kind=k)
    put(su, rr, 9, f'=H{rr}/$H$11', fmt=PCT)
su.cell(11, 2, 'Total sources').font = BOLD; put(su, 11, 3, '=SUM(C5:C8)', bold=True); su['C11'].border = TOP
put(su, 11, 4, '=SUM(D5:D8)', fmt=PCT)
su.cell(11, 7, 'Total uses').font = BOLD; put(su, 11, 8, '=SUM(H5:H9)', bold=True); su['H11'].border = TOP
put(su, 11, 9, '=SUM(I5:I9)', fmt=PCT)
su.cell(13, 2, 'Check: sources − uses').font = BLACK; put(su, 13, 3, '=ROUND(C11-H11,3)')
su.cell(14, 2, 'Sponsor equity % of total capitalization').font = BLACK
put(su, 14, 3, '=C8/(C5+C6+C8)', fmt=PCT); name('eqpct', su, 14, 3)
su.cell(15, 2, 'Entry EV / LTM Adj. EBITDA').font = BLACK; put(su, 15, 3, f"={REF['entry']}", fmt=MULT, kind='l')
su.cell(16, 2, 'Offer price per share ($)').font = BLACK; put(su, 16, 3, f"={REF['offer']}", fmt=USD, kind='l')
su.cell(17, 2, 'Total transaction fees').font = BLACK; put(su, 17, 3, '=H7+H8'); name('fees', su, 17, 3)

# =====================================================================
# PROJECTIONS + DEBT (built together; interest on beginning balances)
# =====================================================================
YEARS = ['LTM Sep-26 / Close', 'FY2027E', 'FY2028E', 'FY2029E', 'FY2030E', 'FY2031E']
pj = sheet('Projections', {c: 12 for c in 'CDEFGH'} | {'I': 4, 'J': 60})
title(pj, 'Projected Income Statement & Free Cash Flow (assumptions-driven)', '$ in millions | Year 0 = LTM Sep-26 base; FY2027E–FY2031E projected')
header(pj, 4, ['($mm)'] + YEARS)
db = sheet('Debt Schedule', {c: 12 for c in 'CDEFGH'} | {'I': 4, 'J': 50})
title(db, 'Debt Schedule – Term Loan B (cash sweep) + Senior Notes', '$ in millions | interest on beginning balances (no circularity)')
header(db, 4, ['($mm)'] + YEARS)
YC = list(range(3, 9))  # C..H
ASM_COL = {3: 'C', 4: 'D', 5: 'E', 6: 'F', 7: 'G', 8: 'H'}  # same columns on Assumptions op block


def a_op(key, c):
    return f"Assumptions!${ASM_COL[c]}${OP[key]}"


P = {}
def prow(r, lab, key, bold=False, fmt=NUM):
    pj.cell(r, 2, lab).font = BOLD if bold else BLACK
    P[key] = r

prow(5, 'Net sales', 'rev', bold=True)
put(pj, 5, 3, '=Historicals!$F$6', kind='l')
for c in YC[1:]:
    put(pj, 5, c, f'={CL(c-1)}5*(1+{a_op("g", c)})', bold=True)
prow(6, '  % growth', 'g')
for c in YC[1:]:
    put(pj, 6, c, f'={CL(c)}5/{CL(c-1)}5-1', fmt=PCT)
prow(7, 'Adj. EBITDA', 'ebitda', bold=True)
put(pj, 7, 3, f"={REF['ebitda0']}", kind='l')
for c in YC[1:]:
    put(pj, 7, c, f'={CL(c)}5*{a_op("m", c)}', bold=True)
prow(8, '  % margin', 'm')
for c in YC:
    put(pj, 8, c, f'={CL(c)}7/{CL(c)}5', fmt=PCT)
prow(9, 'Less: D&A', 'da')
put(pj, 9, 3, '=Historicals!$F$15', kind='l')
for c in YC[1:]:
    put(pj, 9, c, f'={CL(c)}5*{a_op("da", c)}')
prow(10, 'Adj. EBIT', 'ebit', bold=True)
for c in YC:
    put(pj, 10, c, f'={CL(c)}7-{CL(c)}9', bold=True)
prow(11, 'Less: net interest expense', 'int')
for c in YC[1:]:
    put(pj, 11, c, f"='Debt Schedule'!{CL(c)}27", kind='l')
prow(12, 'Pre-tax income', 'ebt')
for c in YC[1:]:
    put(pj, 12, c, f'={CL(c)}10-{CL(c)}11')
prow(13, 'Less: cash taxes', 'taxes')
for c in YC[1:]:
    put(pj, 13, c, f"=MAX(0,{CL(c)}12*{REF['tax']})")
prow(14, 'Net income (pro forma, pre-SBC)', 'ni', bold=True)
for c in YC[1:]:
    put(pj, 14, c, f'={CL(c)}12-{CL(c)}13', bold=True)
section(pj, 16, 'Levered free cash flow', 7)
prow(17, 'Net income', 'ni2')
for c in YC[1:]:
    put(pj, 17, c, f'={CL(c)}14')
prow(18, 'Plus: D&A', 'da2')
for c in YC[1:]:
    put(pj, 18, c, f'={CL(c)}9')
prow(19, 'Less: capex', 'capex')
for c in YC[1:]:
    put(pj, 19, c, f'=-{CL(c)}5*{a_op("capex", c)}')
prow(20, 'Trade working capital (balance)', 'nwcbal')
for c in YC:
    put(pj, 20, c, f'={CL(c)}5*{a_op("nwc", c)}')
prow(21, 'Less: increase in working capital', 'dnwc')
for c in YC[1:]:
    put(pj, 21, c, f'=-({CL(c)}20-{CL(c-1)}20)')
prow(22, 'Levered free cash flow (pre-debt repayment)', 'fcf', bold=True)
for c in YC[1:]:
    put(pj, 22, c, f'=SUM({CL(c)}17:{CL(c)}19)+{CL(c)}21', bold=True)
    pj.cell(22, c).border = TOP
prow(23, '  FCF / Adj. EBITDA', 'conv')
for c in YC[1:]:
    put(pj, 23, c, f'={CL(c)}22/{CL(c)}7', fmt=PCT)
pj.cell(25, 2, 'Note: SBC is added back in Adj. EBITDA and treated as non-cash post-close (management equity pool).').font = SUB
pj.cell(26, 2, 'Note: Year-0 Adj. EBITDA / D&A / sales are actual LTM Sep-26 figures from SEC filings; everything to the right is an assumption.').font = SUB
pj.freeze_panes = 'C5'

# ---- Debt schedule ----
def drow(r, lab, bold=False):
    db.cell(r, 2, lab).font = BOLD if bold else BLACK

section(db, 5, 'Cash flow available for debt repayment', 7)
drow(6, 'Levered FCF (from Projections)')
for c in YC[1:]:
    put(db, 6, c, f'=Projections!{CL(c)}22', kind='l')
drow(7, 'Beginning cash')
for c in YC[1:]:
    put(db, 7, c, f'={CL(c-1)}11')
drow(8, 'Less: mandatory TLB amortization')
for c in YC[1:]:
    put(db, 8, c, f'=-{CL(c)}15')
drow(9, 'Less: minimum cash')
for c in YC[1:]:
    put(db, 9, c, f"=-{REF['mincash']}", kind='l')
drow(10, 'Cash available for optional prepayment', bold=True)
for c in YC[1:]:
    put(db, 10, c, f'=SUM({CL(c)}6:{CL(c)}9)', bold=True)
drow(11, 'Ending cash', bold=True)
put(db, 11, 3, f"={REF['mincash']}", kind='l', bold=True)
for c in YC[1:]:
    put(db, 11, c, f'={CL(c)}7+{CL(c)}6-{CL(c)}15-{CL(c)}16', bold=True)

section(db, 13, 'Term Loan B', 7)
drow(14, 'Beginning balance')
for c in YC[1:]:
    put(db, 14, c, f'={CL(c-1)}17')
drow(15, 'Mandatory amortization')
for c in YC[1:]:
    put(db, 15, c, f"=MIN({CL(c)}14,$C$17*{REF['amort']})")
drow(16, 'Optional prepayment (cash sweep)')
for c in YC[1:]:
    put(db, 16, c, f"=MAX(0,MIN({CL(c)}14-{CL(c)}15,{CL(c)}10*{REF['sweep']}))")
drow(17, 'Ending balance', bold=True)
put(db, 17, 3, f"={REF['tl0']}", kind='l', bold=True)
for c in YC[1:]:
    put(db, 17, c, f'={CL(c)}14-{CL(c)}15-{CL(c)}16', bold=True)
drow(18, 'Interest expense (beginning balance × rate)')
for c in YC[1:]:
    put(db, 18, c, f"={CL(c)}14*{REF['tlr']}")

section(db, 20, 'Senior unsecured notes (bullet)', 7)
drow(21, 'Ending balance', bold=True)
put(db, 21, 3, f"={REF['notes0']}", kind='l', bold=True)
for c in YC[1:]:
    put(db, 21, c, f'={CL(c-1)}21', bold=True)
drow(22, 'Interest expense')
for c in YC[1:]:
    put(db, 22, c, f"={CL(c-1)}21*{REF['nr']}")

section(db, 24, 'Interest summary', 7)
drow(25, 'Total cash interest expense')
for c in YC[1:]:
    put(db, 25, c, f'={CL(c)}18+{CL(c)}22')
drow(26, 'Less: interest income on beginning cash')
for c in YC[1:]:
    put(db, 26, c, f"=-{CL(c)}7*{REF['cashr']}")
drow(27, 'Net interest expense', bold=True)
for c in YC[1:]:
    put(db, 27, c, f'={CL(c)}25+{CL(c)}26', bold=True)

section(db, 29, 'Credit statistics', 7)
drow(30, 'Total debt', bold=True)
for c in YC:
    put(db, 30, c, f'={CL(c)}17+{CL(c)}21', bold=True)
drow(31, 'Net debt')
for c in YC:
    put(db, 31, c, f'={CL(c)}30-{CL(c)}11')
drow(32, 'Total debt / Adj. EBITDA')
for c in YC:
    put(db, 32, c, f'={CL(c)}30/Projections!{CL(c)}7', fmt=MULT)
drow(33, 'Net debt / Adj. EBITDA')
for c in YC:
    put(db, 33, c, f'={CL(c)}31/Projections!{CL(c)}7', fmt=MULT)
drow(34, 'Adj. EBITDA / cash interest')
for c in YC[1:]:
    put(db, 34, c, f'=Projections!{CL(c)}7/{CL(c)}25', fmt=MULT)
drow(35, 'Cumulative TLB paydown (% of original)')
for c in YC[1:]:
    put(db, 35, c, f'=1-{CL(c)}17/$C$17', fmt=PCT)
drow(36, 'Check: ending cash ≥ minimum (1 = OK)')
for c in YC[1:]:
    put(db, 36, c, f"=IF({CL(c)}11>={REF['mincash']}-0.001,1,0)", fmt='0')
db.freeze_panes = 'C5'

# =====================================================================
# RETURNS
# =====================================================================
rt = sheet('Returns', {c: 12 for c in 'CDEFGH'} | {'I': 4, 'J': 60})
title(rt, 'Sponsor Returns & Value Creation', '$ in millions | exit at 12/31/2031')
section(rt, 4, 'Exit valuation (FY2031E)', 7)
items = [
    (5, 'FY2031E Adj. EBITDA', '=Projections!$H$7', 'l', NUM),
    (6, 'Exit EV / Adj. EBITDA', f"={REF['exit']}", 'l', MULT),
    (7, 'Exit enterprise value', '=C5*C6', 'f', NUM),
    (8, 'Less: total debt at exit', "=-'Debt Schedule'!$H$30", 'l', NUM),
    (9, 'Plus: cash at exit', "='Debt Schedule'!$H$11", 'l', NUM),
    (10, 'Exit equity value to sponsor', '=SUM(C7:C9)', 'f', NUM),
    (11, 'Sponsor equity invested at close', f"={REF['equity0']}", 'l', NUM),
]
for rr, lab, f, k, fmt in items:
    rt.cell(rr, 2, lab).font = BOLD if rr in (7, 10) else BLACK
    put(rt, rr, 3, f, fmt=fmt, kind=k, bold=rr in (7, 10))
section(rt, 13, 'Sponsor cash flows', 7)
header(rt, 14, ['', 'Close', 'FY2027E', 'FY2028E', 'FY2029E', 'FY2030E', 'FY2031E'])
rt.cell(15, 2, 'Equity (investment) / proceeds').font = BLACK
put(rt, 15, 3, '=-C11')
for c in range(4, 8):
    put(rt, 15, c, 0, kind='i')
put(rt, 15, 8, '=C10')
rt.cell(17, 2, 'IRR').font = BOLD; put(rt, 17, 3, '=IRR(C15:H15)', fmt=PCT, bold=True); name('irr', rt, 17, 3)
rt.cell(18, 2, 'MOIC').font = BOLD; put(rt, 18, 3, '=C10/C11', fmt=MULT, bold=True); name('moic', rt, 18, 3)
rt.cell(19, 2, 'Check: MOIC^(1/5) − 1 − IRR (≈0)').font = BLACK; put(rt, 19, 3, '=ROUND(C18^(1/5)-1-C17,6)', fmt='0.000000')
for rr in (17, 18):
    rt.cell(rr, 3).fill = OUT_FILL; rt.cell(rr, 3).border = BOX

section(rt, 21, 'Value creation bridge (sponsor equity, $mm)', 7)
bridge = [
    (22, 'Sponsor equity invested', '=C11'),
    (23, 'EBITDA growth (ΔEBITDA × entry multiple)', f"=(Projections!$H$7-Projections!$C$7)*{REF['entry']}"),
    (24, 'Multiple expansion / (contraction)', f"=({REF['exit']}-{REF['entry']})*Projections!$H$7"),
    (25, 'Debt paydown & cash build (Δ net debt)', "='Debt Schedule'!$C$31-'Debt Schedule'!$H$31"),
    (26, 'Transaction fees (value leakage)', f"=-{REF['fees']}"),
    (27, 'Exit equity value', '=SUM(C22:C26)'),
]
for rr, lab, f in bridge:
    rt.cell(rr, 2, lab).font = BOLD if rr in (22, 27) else BLACK
    put(rt, rr, 3, f, bold=rr in (22, 27))
    if rr not in (22, 27):
        put(rt, rr, 4, f'=C{rr}/(C$27-C$22)', fmt=PCT)
rt.cell(21, 4, '% of gain').font = BOLD
rt.cell(28, 2, 'Check: bridge − exit equity (≈0)').font = BLACK; put(rt, 28, 3, '=ROUND(C27-C10,3)')
rt.cell(30, 2, 'Bridge identity: Exit equity = Entry multiple × EBITDA0 + Δ… − Net debt0 + fees − fees; equity0 = EV + fees + min cash − new debt.').font = SUB

# =====================================================================
# LEVERAGE SCENARIOS (helper for sensitivity; replicates Debt Schedule logic)
# =====================================================================
lv = sheet('Leverage Calc', {c: 11 for c in 'CDEFGHI'})
title(lv, 'Helper: debt schedule re-run at alternative leverage levels (feeds Sensitivity tab)',
      'Same logic as Debt Schedule; TLB / notes split held at base-case proportions. Operating lines link to Projections.')
LEV_LEVELS_OFF = [-1.0, -0.5, 0.0, 0.5, 1.0]
header(lv, 4, ['Operating lines (leverage-independent)', 'Close', 'FY2027E', 'FY2028E', 'FY2029E', 'FY2030E', 'FY2031E'])
for i, (lab, pr) in enumerate([('Adj. EBITDA', 7), ('D&A', 9), ('Capex (negative)', 19), ('Δ working capital (negative)', 21)]):
    rr = 5 + i
    lv.cell(rr, 2, lab).font = BLACK
    for c in YC:
        if c == 3 and pr in (19, 21):
            continue
        put(lv, rr, c, f'=Projections!{CL(c)}{pr}', kind='l')
LEV_OUT = []  # (lev cell, exit net debt cell, equity cell)
r0 = 10
for s, off in enumerate(LEV_LEVELS_OFF):
    b = r0 + s * 13
    section(lv, b, f'Scenario {s+1}', 7)
    lv.cell(b + 1, 2, 'Total leverage (x)').font = BLACK
    put(lv, b + 1, 3, f"={REF['totx']}+({off})", fmt=MULT)
    lv.cell(b + 2, 2, 'TLB / Notes at close').font = BLACK
    put(lv, b + 2, 3, f"=C{b+1}*{REF['ebitda0']}*{REF['tlx']}/{REF['totx']}")
    put(lv, b + 2, 4, f"=C{b+1}*{REF['ebitda0']}*{REF['nx']}/{REF['totx']}")
    labels = ['TLB beginning', 'Cash beginning', 'Net interest', 'Cash taxes', 'Levered FCF', 'Mandatory amort.', 'Sweep', 'TLB ending', 'Cash ending']
    for k, lab in enumerate(labels):
        lv.cell(b + 3 + k, 2, lab).font = BLACK
    TLb, CAb, INT, TAX, FCF, MAN, SWP, TLe, CAe = [b + 3 + k for k in range(9)]
    put(lv, TLe, 3, f'=C{b+2}'); put(lv, CAe, 3, f"={REF['mincash']}", kind='l')
    for c in YC[1:]:
        X, Xp = CL(c), CL(c - 1)
        put(lv, TLb, c, f'={Xp}{TLe}')
        put(lv, CAb, c, f'={Xp}{CAe}')
        put(lv, INT, c, f"={X}{TLb}*{REF['tlr']}+$D${b+2}*{REF['nr']}-{X}{CAb}*{REF['cashr']}")
        put(lv, TAX, c, f"=MAX(0,({X}$5-{X}$6-{X}{INT})*{REF['tax']})")
        put(lv, FCF, c, f'={X}$5-{X}{TAX}-{X}{INT}+{X}$7+{X}$8')
        put(lv, MAN, c, f"=MIN({X}{TLb},$C${b+2}*{REF['amort']})")
        put(lv, SWP, c, f"=MAX(0,MIN({X}{TLb}-{X}{MAN},({X}{CAb}+{X}{FCF}-{X}{MAN}-{REF['mincash']})*{REF['sweep']}))")
        put(lv, TLe, c, f'={X}{TLb}-{X}{MAN}-{X}{SWP}')
        put(lv, CAe, c, f'={X}{CAb}+{X}{FCF}-{X}{MAN}-{X}{SWP}')
    lv.cell(b + 12, 2, 'Exit net debt / sponsor equity at close').font = BOLD
    put(lv, b + 12, 3, f'=H{TLe}+$D${b+2}-H{CAe}', bold=True)
    put(lv, b + 12, 4, f"={REF['ev']}*(1+{REF['advfee']})+{REF['finfee']}*(C{b+2}+D{b+2})+{REF['mincash']}-(C{b+2}+D{b+2})", bold=True)
    LEV_OUT.append((f"'Leverage Calc'!$C${b+1}", f"'Leverage Calc'!$C${b+12}", f"'Leverage Calc'!$D${b+12}"))
chk_r = r0 + 5 * 13 + 1
lv.cell(chk_r, 2, 'Check: base scenario exit net debt − Debt Schedule (≈0)').font = BOLD
put(lv, chk_r, 3, f"=ROUND({LEV_OUT[2][1]}-'Debt Schedule'!$H$31,3)")
lv.cell(chk_r + 1, 2, 'Check: base scenario equity − Sources & Uses (≈0)').font = BOLD
put(lv, chk_r + 1, 3, f"=ROUND({LEV_OUT[2][2]}-{REF['equity0']},3)")

# =====================================================================
# SENSITIVITY
# =====================================================================
sn = sheet('Sensitivity', {c: 10 for c in 'CDEFGHI'} | {'B': 34})
title(sn, 'Returns Sensitivity Tables (live formulas – no data tables or macros)',
      'Entry-multiple tables are exact: debt is sized off EBITDA, so only the equity cheque changes. Leverage table re-runs the debt schedule on the Leverage Calc tab.')
OFF = [-1.0, -0.5, 0.0, 0.5, 1.0]
E5 = 'Projections!$H$7'
ND5 = "'Debt Schedule'!$H$31"
EQ_ENTRY = lambda m: f"({m}*{REF['ebitda0']}*(1+{REF['advfee']})+{REF['finfee']}*{REF['newdebt']}+{REF['mincash']}-{REF['newdebt']})"


def grid(top, ttl, row_lab, row_axis, metric):
    section(sn, top, ttl, 7)
    sn.cell(top + 1, 2, f'{row_lab} ↓   |   Exit EV / Adj. EBITDA →').font = BOLD
    for j, o in enumerate(OFF):
        put(sn, top + 1, 4 + j, f"={REF['exit']}+({o}/0.5)*{REF['step']}", fmt=MULT1, bold=True)
        sn.cell(top + 1, 4 + j).fill = SEC_FILL
    for i in range(5):
        rr = top + 2 + i
        put(sn, rr, 3, row_axis(i), fmt=MULT1, bold=True)
        sn.cell(rr, 3).fill = SEC_FILL
        for j in range(5):
            cc = 4 + j
            put(sn, rr, cc, metric(i, f'{CL(cc)}${top+1}', f'$C{rr}'), fmt=PCT if 'IRR' in ttl else MULT)
            if i == 2 and j == 2:
                sn.cell(rr, cc).border = BOX; sn.cell(rr, cc).font = BOLDBLK
    return top + 8

irr_entry = lambda i, x, m: f"=(({x}*{E5}-{ND5})/{EQ_ENTRY(m)})^(1/{REF['hold']})-1"
moic_entry = lambda i, x, m: f"=({x}*{E5}-{ND5})/{EQ_ENTRY(m)}"
nr = grid(4, 'Table 1: IRR – entry multiple vs exit multiple', 'Entry EV / Adj. EBITDA',
          lambda i: f"={REF['entry']}+({OFF[i]}/0.5)*{REF['step']}", irr_entry)
nr = grid(nr, 'Table 2: MOIC – entry multiple vs exit multiple', 'Entry EV / Adj. EBITDA',
          lambda i: f"={REF['entry']}+({OFF[i]}/0.5)*{REF['step']}", moic_entry)
irr_lev = lambda i, x, m: f"=(({x}*{E5}-{LEV_OUT[i][1]})/{LEV_OUT[i][2]})^(1/{REF['hold']})-1"
moic_lev = lambda i, x, m: f"=({x}*{E5}-{LEV_OUT[i][1]})/{LEV_OUT[i][2]}"
nr = grid(nr, 'Table 3: IRR – total leverage vs exit multiple', 'Total debt / LTM Adj. EBITDA',
          lambda i: f"={LEV_OUT[i][0]}", irr_lev)
nr = grid(nr, 'Table 4: MOIC – total leverage vs exit multiple', 'Total debt / LTM Adj. EBITDA',
          lambda i: f"={LEV_OUT[i][0]}", moic_lev)
sn.cell(nr, 2, 'Check: Table 1 & 3 centre cells − Returns IRR (≈0)').font = BOLD
put(sn, nr, 3, f"=ROUND(F8-{REF['irr']},6)", fmt='0.000000')
put(sn, nr, 4, f"=ROUND(F{8+16}-{REF['irr']},6)", fmt='0.000000')
SENS_CHECK = (nr, 3)

# =====================================================================
# COVER outputs + checks
# =====================================================================
outs = [('Offer price per share', f"={REF['offer']}", USD), ('Offer premium', f"={REF['prem']}", PCT),
        ('Entry enterprise value ($mm)', f"={REF['ev']}", NUM), ('Entry EV / LTM Adj. EBITDA', f"={REF['entry']}", MULT),
        ('Total leverage at close', f"={REF['totx']}", MULT), ('Sponsor equity ($mm)', f"={REF['equity0']}", NUM),
        ('Equity % of capitalization', f"={REF['eqpct']}", PCT), ('Exit multiple', f"={REF['exit']}", MULT),
        ('Sponsor IRR (5-yr)', f"={REF['irr']}", PCT), ('Sponsor MOIC', f"={REF['moic']}", MULT),
        ('Net debt / EBITDA at exit', "='Debt Schedule'!$H$33", MULT)]
r = COVER_OUT_ROW + 1
for lab, f, fmt in outs:
    cv.cell(r, 2, lab).font = BLACK; put(cv, r, 3, f, fmt=fmt, kind='l'); r += 1
r += 1
cv.cell(r, 2, 'Model integrity checks (all should be 0)').font = BOLD; r += 1
checks = [('Sources − uses', "='Sources & Uses'!$C$13"), ('Bridge − exit equity', '=Returns!$C$28'),
          ('Leverage helper vs Debt Schedule', f"='Leverage Calc'!$C${chk_r}"),
          ('Leverage helper equity vs S&U', f"='Leverage Calc'!$C${chk_r+1}"),
          ('Sensitivity centre vs IRR', f"=Sensitivity!$C${SENS_CHECK[0]}+Sensitivity!$D${SENS_CHECK[0]}"),
          ('Min-cash breaches (count)', "=5-SUM('Debt Schedule'!$D$36:$H$36)")]
for lab, f in checks:
    cv.cell(r, 2, lab).font = BLACK; put(cv, r, 3, f, fmt='0.000', kind='l'); r += 1

wb.calculation.fullCalcOnLoad = True
out = ROOT / 'model/Mattel_LBO_Model_src.xlsx'
wb.save(out)
print('saved', out)
