"""Pull Mattel (CIK 0000063276) financials from SEC EDGAR XBRL companyfacts.
Fetched with: curl -A "Tanner Lyon 355166184+tannerlyon525-cloud@users.noreply.github.com" https://data.sec.gov/api/xbrl/companyfacts/CIK0000063276.json
All values in USD millions. LTM = FY2025 + 9M2026 - 9M2025."""
import json
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
d = json.load(open(ROOT/'data/CIK0000063276.json'))
g = d['facts']['us-gaap']

def dur(tag, start, end):
    for v in g[tag]['units']['USD']:
        if v.get('start') == start and v['end'] == end:
            return v['val'] / 1e6, v['accn'], v['form']
    raise KeyError((tag, start, end))

def inst(tag, end):
    for v in g[tag]['units']['USD']:
        if v['end'] == end and 'start' not in v:
            return v['val'] / 1e6, v['accn'], v['form']
    raise KeyError((tag, end))

FLOW = {
    'Revenue': 'RevenueFromContractWithCustomerExcludingAssessedTax',
    'COGS': 'CostOfGoodsAndServicesSold',
    'GrossProfit': 'GrossProfit',
    'Advertising': 'MarketingAndAdvertisingExpense',
    'OtherSGA': 'OtherSellingGeneralAndAdministrativeExpense',
    'EBIT': 'OperatingIncomeLoss',
    'DA': 'DepreciationDepletionAndAmortization',
    'SBC': 'ShareBasedCompensation',
    'InterestExpense': ['InterestExpense', 'InterestExpenseNonoperating'],
    'InterestIncome': 'InvestmentIncomeInterest',
    'PreTax': 'IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest',
    'Tax': 'IncomeTaxExpenseBenefit',
    'NetIncome': 'NetIncomeLoss',
    'CFO': 'NetCashProvidedByUsedInOperatingActivities',
    'Capex': 'PaymentsToAcquireOtherPropertyPlantAndEquipment',
    'Buybacks': 'PaymentsForRepurchaseOfCommonStock',
}
BAL = {
    'Cash': 'CashAndCashEquivalentsAtCarryingValue',
    'TotalDebt': 'LongTermDebt',
    'AR': 'AccountsReceivableNetCurrent',
    'Inventory': 'InventoryNet',
    'AP': 'AccountsPayableCurrent',
    'AccruedLiab': 'AccruedLiabilitiesCurrent',
}
def get_flow(tags, s, e):
    tags = tags if isinstance(tags, list) else [tags]
    for t in tags:
        try: return dur(t, s, e)
        except KeyError: pass
    raise KeyError((tags, s, e))

out = {'annual': {}, 'ltm_sep2026': {}, 'balance': {}, 'sources': {}}
for fy in (2023, 2024, 2025):
    row = {}
    for k, t in FLOW.items():
        try:
            v, accn, form = get_flow(t, f'{fy}-01-01', f'{fy}-12-31')
            row[k] = round(v, 3); out['sources'][f'{k}_FY{fy}'] = f'{form} accn {accn}'
        except KeyError:
            row[k] = None
    for k, t in BAL.items():
        v, accn, form = inst(t, f'{fy}-12-31'); row[k] = round(v, 3)
    out['annual'][f'FY{fy}'] = row
for k, t in FLOW.items():
    try:
        fy, _, _ = get_flow(t, '2025-01-01', '2025-12-31')
        a, accn, _ = get_flow(t, '2026-01-01', '2026-09-30')
        b, _, _ = get_flow(t, '2025-01-01', '2025-09-30')
        out['ltm_sep2026'][k] = round(fy + a - b, 3)
        out['sources'][f'{k}_9M2026'] = f'10-Q accn {accn}'
    except KeyError:
        out['ltm_sep2026'][k] = None
for k, t in BAL.items():
    v, accn, form = inst(t, '2026-09-30'); out['balance'][k] = round(v, 3)
    out['sources'][f'{k}_2026-09-30'] = f'{form} accn {accn}'
sh = [v for v in d['facts']['dei']['EntityCommonStockSharesOutstanding']['units']['shares']][-1]
out['balance']['SharesOutstanding_mm'] = sh['val'] / 1e6
out['sources']['SharesOutstanding'] = f"{sh['form']} cover page, as of {sh['end']}, accn {sh['accn']}"
inc = [v for v in g['IncrementalCommonSharesAttributableToShareBasedPaymentArrangements']['units']['shares'] if v.get('start') == '2025-01-01' and v['end'] == '2025-12-31'][0]
out['balance']['DilutiveShares_FY2025_mm'] = inc['val'] / 1e6
json.dump(out, open(ROOT/'data/mattel_financials.json', 'w'), indent=1)
print(json.dumps({k: out[k] for k in ('annual', 'ltm_sep2026', 'balance')}, indent=1))
