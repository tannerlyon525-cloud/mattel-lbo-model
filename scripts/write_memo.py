"""Write the investment memo (README.md + memo/Mattel_LBO_Memo.pdf).
Every number is read from the LibreOffice-recalculated model or the SEC extract."""
import json, re
from pathlib import Path
from openpyxl import load_workbook
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, ListFlowable, ListItem

ROOT = Path(__file__).resolve().parents[1]
wb = load_workbook(ROOT / 'model/Mattel_LBO_Model.xlsx', data_only=True)
SC = {s['scenario'].split(':')[0]: s for s in json.load(open(ROOT / 'model/scenario_results.json'))}
H, A, S, P, DB, R, SN = (wb[n] for n in ['Historicals', 'Assumptions', 'Sources & Uses', 'Projections', 'Debt Schedule', 'Returns', 'Sensitivity'])
SEC = json.load(open(ROOT / 'data/mattel_financials.json'))

v = dict(price=A['C5'].value, hi52=A['C6'].value, prem=A['C7'].value, offer=A['C8'].value, fdso=A['C11'].value,
         eqp=A['C12'].value, ev=A['C15'].value, ebitda0=A['C16'].value, entry=A['C17'].value, curmult=A['C19'].value,
         tl=S['C5'].value, notes=S['C6'].value, eq=S['C8'].value, eqpct=S['C14'].value, fees=S['C17'].value,
         debt=DB['C30'].value, lev0=DB['C32'].value, lev5=DB['H32'].value, tlpaid=DB['H35'].value,
         e5=P['H7'].value, m5=P['H8'].value, rev5=P['H5'].value, exit=R['C6'].value, exitev=R['C7'].value,
         exiteq=R['C10'].value, irr=R['C17'].value, moic=R['C18'].value,
         b_eb=R['C23'].value, b_mx=R['C24'].value, b_dp=R['C25'].value, b_fee=R['C26'].value,
         p_eb=R['D23'].value, p_dp=R['D25'].value, cum_fcf=sum(P.cell(22, c).value for c in range(4, 9)),
         int1=DB['D34'].value, tlr=A['C26'].value if False else None)
# find financing inputs by label (robust to row moves)
def alab(label):
    for r in range(1, A.max_row + 1):
        if A.cell(r, 2).value == label:
            return A.cell(r, 3).value
v['tlr'] = alab('Term Loan B all-in cash interest rate'); v['nr'] = alab('Senior notes coupon')
v['tlx'] = alab('Term Loan B (x LTM Adj. EBITDA)'); v['nx'] = alab('Senior unsecured notes (x LTM Adj. EBITDA)')
v['mincash'] = alab('Minimum cash balance'); v['tax'] = alab('Cash tax rate (on EBIT − net interest)')
v['m0'] = P['C8'].value
v['irr_lo_exit'] = SN['D8'].value      # entry base, exit -1.0x
v['irr_e925_x925'] = SN['D6'].value
v['irr_e975_x975'] = SN['E7'].value
v['irr_lev4'] = SN['F22'].value; v['irr_lev6'] = SN['F26'].value
ann = SEC['annual']
fcf = {fy: ann[fy]['CFO'] - ann[fy]['Capex'] for fy in ann}
adj = {fy: ann[fy]['EBIT'] + ann[fy]['DA'] + ann[fy]['SBC'] for fy in ann}
h2_share = 1 - 1845.191 / ann['FY2025']['Revenue']  # H1 FY2025 sales from 10-Q (Q2 2025, YTD)
dn, up = SC['Downside'], SC['Management-style upside']
# implied price at 9.75x entry
ev975 = 9.75 * v['ebitda0']; px975 = (ev975 - (A['C13'].value - A['C14'].value)) / v['fdso']

m = lambda x: f"${x:,.0f}m"
bn = lambda x: f"${x/1000:,.2f}bn"
pc = lambda x: f"{x:.1%}"
xx = lambda x: f"{x:.1f}x"
xx2 = lambda x: f"{x:.2f}x"

blocks = []
B = blocks.append
B(('title', 'Mattel, Inc. (NASDAQ: MAT) – Take-Private LBO Analysis'))
B(('sub', 'Investment memo | Tanner Lyon, UC Berkeley | November 10, 2026 | Educational portfolio project – not investment advice'))
B(('h2', f"Recommendation: PROCEED TO DILIGENCE, bid ceiling ${v['offer']:.2f}/share – base case {pc(v['irr'])} IRR / {xx2(v['moic'])} MOIC"))
B(('p', f"A sponsor acquisition of Mattel at **${v['offer']:.2f} per share** ({pc(v['prem'])} premium to the ${v['price']:.2f} close on 11/10/2026) implies an "
        f"**entry enterprise value of {bn(v['ev'])}**, or **{xx2(v['entry'])} LTM Sep-26 Adj. EBITDA** of {m(v['ebitda0'])} (the stock trades at {xx(v['curmult'])} today). "
        f"Financed with **{xx(v['lev0'])} total leverage** ({m(v['debt'])}) and a **{bn(v['eq'])} equity cheque** ({pc(v['eqpct'])} of capitalization), the base case returns "
        f"**{pc(v['irr'])} IRR and {xx2(v['moic'])} MOIC** over five years, exiting at the entry multiple. That clears a 15% hurdle but not a 20% one, and "
        f"{pc(v['p_eb'])} of the equity gain depends on a margin recovery that has to be underwritten in diligence. Recommendation: advance, but do not pay above ${v['offer']:.2f}."))
B(('table', [['Metric', 'Base case', 'Downside', 'Upside'],
             ['FY2031E Adj. EBITDA', m(v['e5']), m(dn['exit_ebitda']), m(up['exit_ebitda'])],
             ['Exit multiple', xx2(v['exit']), xx2(dn['exit_mult']), xx2(up['exit_mult'])],
             ['Sponsor IRR', pc(v['irr']), pc(dn['irr']), pc(up['irr'])],
             ['MOIC', xx2(v['moic']), xx2(dn['moic']), xx2(up['moic'])],
             ['Net debt / EBITDA at exit', xx(DB['H33'].value), xx(dn['exit_net_debt_x']), xx(up['exit_net_debt_x'])]]))
B(('note', f"Downside: 1% annual growth, margin flat at the LTM {pc(v['m0'])}, exit 1.0x below entry. Upside: margin returns to the FY2024 peak of 17.5% by FY2031. "
           f"Each case is a full re-run of the Excel model."))
B(('h2', 'Investment thesis'))
B(('bullets', [
    f"**Cash generative, under-levered today.** FY2023–25 free cash flow (CFO − capex) was {m(fcf['FY2023'])}, {m(fcf['FY2024'])} and {m(fcf['FY2025'])}. "
    f"Net debt was only {xx(H['E45'].value)} Adj. EBITDA at FY2025, and Mattel spent {m(ann['FY2024']['Buybacks'] + ann['FY2025']['Buybacks'])} on buybacks in FY2024–25, which is debt capacity a sponsor can use.",
    f"**Asset-light, low capex.** Capex ran 1.6–2.9% of sales over FY2023–LTM, so under the base assumptions about {pc(v['cum_fcf'] / sum(P.cell(7, c).value for c in range(4, 9)))} of projected Adj. EBITDA turns into levered FCF after interest and tax.",
    f"**Margin recovery is achievable but not heroic.** Adj. EBITDA margin was {pc(adj['FY2024'] / ann['FY2024']['Revenue'])} in FY2024 and is {pc(v['m0'])} LTM, hit by higher A&P and cost pressure. "
    f"The base case assumes it recovers to {pc(v['m5'])} by FY2031, still below the FY2024 peak, on sales growth of only 2–3% a year.",
    f"**Durable owned IP** (Barbie, Hot Wheels, Fisher-Price, American Girl, UNO) supports licensing and entertainment optionality that the base case does not count.",
]))
B(('h2', 'Value creation bridge'))
B(('p', f"Equity grows from {bn(v['eq'])} to {bn(v['exiteq'])}. **EBITDA growth contributes {m(v['b_eb'])} ({pc(v['p_eb'])})** and **debt paydown and cash build contribute {m(v['b_dp'])} ({pc(v['p_dp'])})**. "
        f"**Multiple expansion contributes {m(v['b_mx'])}** because the exit is held at the entry multiple. Fees cost {m(-v['b_fee'])}. "
        f"Leverage falls from {xx(v['lev0'])} to {xx(v['lev5'])} as the 100% cash sweep retires {pc(v['tlpaid'])} of the Term Loan B."))
B(('img', ROOT / 'charts/value_creation_bridge.png', 5.6))
B(('h2', 'Key risks & mitigants'))
B(('bullets', [
    f"**Paying a control premium for a multiple the market won't pay.** Entry is {xx(v['entry'])} against {xx(v['curmult'])} today. If the exit happens 1.0x lower, IRR falls to {pc(v['irr_lo_exit'])}. "
    f"Mitigant: at a 9.75x entry (~${px975:.2f}/share) with a 9.75x exit, IRR is {pc(v['irr_e975_x975'])}.",
    f"**Margin execution.** Tariffs on imported product, freight and A&P intensity could keep margins near the LTM level; the downside case returns only {pc(dn['irr'])}. Diligence: sourcing footprint, price elasticity, cost-program run-rate.",
    f"**Seasonality and liquidity.** About {pc(h2_share)} of FY2025 sales fell in H2, and working capital peaks in Q3. The model assumes an undrawn ABL revolver and closes on the Q3 balance sheet (seasonal cash low).",
    "**Retailer concentration and hit-driven demand.** Sales are concentrated in a few large mass retailers, and entertainment-driven spikes (e.g., film tie-ins) are hard to repeat.",
    f"**Rates and leverage.** Year-1 EBITDA/cash interest is {xx(v['int1'])}. Leverage from 4.0x to 6.0x moves IRR only between {pc(v['irr_lev4'])} and {pc(v['irr_lev6'])}, so returns come from operations, not financial engineering.",
    f"**Shareholder approval.** The ${v['offer']:.2f} offer is below the ${v['hi52']:.2f} 52-week high, so holders may push back.",
]))
B(('img', ROOT / 'charts/returns_sensitivity_heatmap.png', 7.0))
B(('h2', 'Transaction structure (assumptions)'))
B(('p', f"Sources: Term Loan B {m(v['tl'])} ({xx(v['tlx'])}, {v['tlr']:.2%}, 1% amortization, 100% sweep), senior notes {m(v['notes'])} ({xx(v['nx'])}, {v['nr']:.2%} bullet), "
        f"existing cash {m(A['C14'].value)}, and sponsor equity {m(v['eq'])}. Uses: equity purchase {m(v['eqp'])} ({v['fdso']:.1f}mm diluted shares), refinancing existing debt {m(A['C13'].value)}, "
        f"fees {m(v['fees'])}, and {m(v['mincash'])} minimum cash. The model uses a {pc(v['tax'])} cash tax rate. Interest is charged on beginning balances, so there are no circular references. "
        "All projections (FY2027E–FY2031E) are my assumptions, with the rationale for each on the Assumptions tab. They are not company guidance."))
B(('h2', 'Data sources'))
B(('bullets', [
    "SEC EDGAR XBRL companyfacts API, Mattel CIK 0000063276 (https://data.sec.gov/api/xbrl/companyfacts/CIK0000063276.json), fetched 11/10/2026. "
    "Filings: 10-K FY2023 (0001628280-24-011371), 10-K FY2024 (0001628280-25-007887), 10-K FY2025 (0001628280-26-010716), 10-Q Q3 2026 (0001628280-26-071218).",
    f"LTM Sep-26 = FY2025 + 9M 2026 − 9M 2025. Shares outstanding: {SEC['balance']['SharesOutstanding_mm']:.1f}mm (10-Q cover, 10/26/2026). Net debt is taken from the 9/30/2026 balance sheet.",
    f"Share price ${v['price']:.2f} (close 11/10/2026) and 52-week high ${v['hi52']:.2f} come from the Yahoo Finance chart API (query1.finance.yahoo.com/v8/finance/chart/MAT).",
    "Adj. EBITDA = reported operating income + D&A + share-based compensation. The model makes no other add-backs (restructuring, etc.), which is conservative compared with company-defined adjusted EBITDA.",
]))
B(('h2', 'Repository'))
B(('p', "`model/Mattel_LBO_Model.xlsx` is the live-formula model (Cover, Historicals, Assumptions, Sources & Uses, Projections, Debt Schedule, Returns, Sensitivity, Leverage Calc). "
        "`charts/` holds the PNG charts, and `scripts/` rebuilds everything: `fetch_data.sh` → `extract_sec.py` → `build_model.py` → LibreOffice recalc → `run_scenarios.py` → `make_charts.py` → `write_memo.py`. "
        ""))

# ---------- Markdown ----------
md = []
for b in blocks:
    t = b[0]
    if t == 'title': md.append(f'# {b[1]}\n')
    elif t == 'sub': md.append(f'*{b[1]}*\n')
    elif t == 'h2': md.append(f'## {b[1]}\n')
    elif t in ('p',): md.append(b[1] + '\n')
    elif t == 'note': md.append(f'*{b[1]}*\n')
    elif t == 'bullets': md.append('\n'.join(f'- {x}' for x in b[1]) + '\n')
    elif t == 'table':
        rows = b[1]
        md.append('| ' + ' | '.join(rows[0]) + ' |\n|' + '---|' * len(rows[0]) + '\n' + '\n'.join('| ' + ' | '.join(r) + ' |' for r in rows[1:]) + '\n')
    elif t == 'img': md.append(f'![{Path(b[1]).stem}]({Path(b[1]).relative_to(ROOT)})\n')
(ROOT / 'README.md').write_text('\n'.join(md))

# ---------- PDF ----------
ss = getSampleStyleSheet()
st = {'title': ParagraphStyle('t', parent=ss['Title'], fontSize=15, leading=18, spaceAfter=2, textColor=colors.HexColor('#1F3864'), alignment=0),
      'sub': ParagraphStyle('s', parent=ss['Normal'], fontSize=7.5, textColor=colors.grey, spaceAfter=4),
      'h2': ParagraphStyle('h', parent=ss['Heading2'], fontSize=10.5, leading=13, spaceBefore=5, spaceAfter=2, textColor=colors.HexColor('#1F3864')),
      'p': ParagraphStyle('p', parent=ss['Normal'], fontSize=8.4, leading=10.6, spaceAfter=3),
      'note': ParagraphStyle('n', parent=ss['Normal'], fontSize=7.2, leading=9, textColor=colors.HexColor('#555555'), spaceAfter=3)}
def rl(s):
    s = s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    s = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', s)
    return re.sub(r'`(.+?)`', r'<font face="Courier">\1</font>', s)
flow = []
for b in blocks:
    t = b[0]
    if t in st: flow.append(Paragraph(rl(b[1]), st[t]))
    elif t == 'bullets':
        flow.append(ListFlowable([ListItem(Paragraph(rl(x), st['p']), leftIndent=10) for x in b[1]], bulletType='bullet', start='•', leftIndent=10, bulletFontSize=7))
    elif t == 'table':
        tb = Table(b[1], colWidths=[2.2 * inch] + [1.25 * inch] * 3)
        tb.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F3864')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                                ('FONTSIZE', (0, 0), (-1, -1), 8), ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                                ('ALIGN', (1, 0), (-1, -1), 'CENTER'), ('BACKGROUND', (1, 1), (1, -1), colors.HexColor('#E2EFDA')),
                                ('GRID', (0, 0), (-1, -1), 0.3, colors.grey), ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5)]))
        flow += [tb, Spacer(1, 3)]
    elif t == 'img':
        from PIL import Image as PI
        w, h = PI.open(b[1]).size; W = b[2] * inch
        flow.append(Image(str(b[1]), width=W, height=W * h / w))
(ROOT / 'memo').mkdir(exist_ok=True)
doc = SimpleDocTemplate(str(ROOT / 'memo/Mattel_LBO_Memo.pdf'), pagesize=letter, leftMargin=0.6 * inch, rightMargin=0.6 * inch,
                        topMargin=0.5 * inch, bottomMargin=0.5 * inch, title='Mattel LBO Memo', author='Tanner Lyon')
doc.build(flow)

print(json.dumps({k: (round(x, 4) if isinstance(x, float) else x) for k, x in v.items()}, indent=0))
