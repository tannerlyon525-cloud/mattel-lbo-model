"""Charts from the LibreOffice-recalculated model (values read from cached formula results)."""
from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from openpyxl import load_workbook
ROOT = Path(__file__).resolve().parents[1]
wb = load_workbook(ROOT / 'model/Mattel_LBO_Model.xlsx', data_only=True)
NAVY, GREEN, RED, GREY = '#1F3864', '#2E7D32', '#C62828', '#9E9E9E'
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 10})
sn = wb['Sensitivity']

def table(top):
    xs = [sn.cell(top + 1, c).value for c in range(4, 9)]
    ys = [sn.cell(r, 3).value for r in range(top + 2, top + 7)]
    z = np.array([[sn.cell(r, c).value for c in range(4, 9)] for r in range(top + 2, top + 7)])
    return xs, ys, z

fig, axes = plt.subplots(1, 2, figsize=(12, 4.8))
for ax, top, ylab, ttl in [(axes[0], 4, 'Entry EV / LTM Adj. EBITDA', 'IRR: entry vs. exit multiple'),
                           (axes[1], 20, 'Total debt / LTM Adj. EBITDA', 'IRR: leverage vs. exit multiple')]:
    xs, ys, z = table(top)
    im = ax.imshow(z, cmap='RdYlGn', vmin=0.08, vmax=0.24, aspect='auto')
    ax.set_xticks(range(5), [f'{x:.2f}x' for x in xs]); ax.set_yticks(range(5), [f'{y:.2f}x' for y in ys])
    ax.set_xlabel('Exit EV / Adj. EBITDA'); ax.set_ylabel(ylab); ax.set_title(ttl, fontweight='bold', color=NAVY)
    for i in range(5):
        for j in range(5):
            ax.text(j, i, f'{z[i, j]:.1%}', ha='center', va='center', fontsize=9,
                    fontweight='bold' if (i, j) == (2, 2) else 'normal')
    ax.add_patch(plt.Rectangle((1.5, 1.5), 1, 1, fill=False, lw=2, ec='black'))
fig.colorbar(im, ax=axes, fraction=0.025, format=matplotlib.ticker.PercentFormatter(1.0))
fig.suptitle('Mattel LBO – sponsor IRR sensitivity (base case boxed)', fontweight='bold')
fig.savefig(ROOT / 'charts/returns_sensitivity_heatmap.png', dpi=200, bbox_inches='tight'); plt.close(fig)

# Value creation bridge
rt = wb['Returns']
vals = [rt[f'C{r}'].value for r in range(22, 28)]
labels = ['Equity\ninvested', 'EBITDA\ngrowth', 'Multiple\nexpansion', 'Debt paydown\n& cash build', 'Transaction\nfees', 'Exit equity\nvalue']
fig, ax = plt.subplots(figsize=(9, 5))
cum = 0
for i, (lab, v) in enumerate(zip(labels, vals)):
    if i in (0, 5):
        ax.bar(i, v, color=NAVY); cum = v if i == 0 else cum; y = v
    else:
        base = cum if v >= 0 else cum + v
        ax.bar(i, abs(v) if abs(v) > 1e-6 else 0.0001, bottom=base, color=GREEN if v >= 0 else RED)
        cum += v; y = cum if v >= 0 else base
    ax.text(i, (v if i in (0, 5) else max(cum, cum - v)) + 120, (f'\\${v:,.0f}m' if v >= 0 else f'–\\${-v:,.0f}m'), ha='center', fontsize=9, fontweight='bold')
ax.set_xticks(range(6), labels); ax.set_ylabel('$ millions')
ax.set_title(f'Value creation bridge: \\${vals[0]/1000:.2f}bn → \\${vals[5]/1000:.2f}bn ({vals[5]/vals[0]:.2f}x MOIC)', fontweight='bold', color=NAVY)
ax.spines[['top', 'right']].set_visible(False)
ax.set_ylim(0, vals[5] * 1.1)
fig.savefig(ROOT / 'charts/value_creation_bridge.png', dpi=200, bbox_inches='tight'); plt.close(fig)

# Debt paydown
dsh = wb['Debt Schedule']
yrs = ['Close', 'FY27E', 'FY28E', 'FY29E', 'FY30E', 'FY31E']
tl = [dsh.cell(17, c).value for c in range(3, 9)]
nt = [dsh.cell(21, c).value for c in range(3, 9)]
lev = [dsh.cell(32, c).value for c in range(3, 9)]
fig, ax = plt.subplots(figsize=(9, 5))
ax.bar(yrs, tl, color=NAVY, label='Term Loan B (swept)')
ax.bar(yrs, nt, bottom=tl, color=GREY, label='Senior notes (bullet)')
ax.set_ylabel('$ millions'); ax.spines[['top']].set_visible(False)
ax2 = ax.twinx(); ax2.plot(yrs, lev, color=RED, marker='o', lw=2, label='Total debt / Adj. EBITDA')
for x, l in zip(yrs, lev): ax2.annotate(f'{l:.1f}x', (x, l), textcoords='offset points', xytext=(0, 8), ha='center', color=RED, fontsize=9)
ax2.set_ylim(0, 6); ax2.set_ylabel('Leverage (x)')
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, loc='upper right', frameon=False)
ax.set_title(f'Debt paydown: {lev[0]:.1f}x → {lev[-1]:.1f}x total leverage over the hold', fontweight='bold', color=NAVY)
fig.savefig(ROOT / 'charts/debt_paydown.png', dpi=200, bbox_inches='tight'); plt.close(fig)
print('charts done')
