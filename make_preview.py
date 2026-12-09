"""Draws docs/preview.png (1280x769, the Fiverr/Upwork image size) from the real report data."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import build_report as b

recon, unpaid, pnl = b.main()
costs = pnl.drop(columns=["Revenue", "Closing cash"]).sum(axis=1)
op = pnl["Revenue"] - costs
gm = 1 - pnl[b.COGS].sum().sum() / pnl["Revenue"].sum()
NAVY, MUTED, RED, GREEN, BG = "#1F3A5F", "#667085", "#B42318", "#2E7D4F", "#F5F7FA"

fig = plt.figure(figsize=(12.8, 7.69), dpi=100, facecolor="white")
fig.text(0.04, 0.92, "Messy exports in, finished report out", fontsize=26, weight="bold", color=NAVY)
fig.text(0.04, 0.875, "Python · pandas · openpyxl   —   bank reconciliation, P&L, cash and receivables in one command",
         fontsize=12.5, color=MUTED)

# left: the raw bank export
ax = fig.add_axes([0.04, 0.08, 0.36, 0.74]); ax.axis("off")
ax.add_patch(FancyBboxPatch((0, 0), 1, 1, boxstyle="round,pad=0,rounding_size=0.02", fc=BG, ec="#D0D7E2"))
ax.text(0.05, 0.94, "BEFORE  ·  bank_statement.csv", fontsize=11, weight="bold", color=MUTED)
lines = (b.HERE / "input" / "bank_statement.csv").read_text(encoding="utf-8").splitlines()[:19]
for i, l in enumerate(lines):
    ax.text(0.05, 0.87 - i * 0.044, l[:44], fontsize=9.2, family="monospace", color="#344054")

# right: the report
x0 = 0.44
fig.text(x0, 0.80, "AFTER  ·  monthly_report.xlsx", fontsize=11, weight="bold", color=MUTED)
kpis = [("Revenue", f"{pnl['Revenue'].sum():,.0f}"), ("Gross margin", f"{gm:.0%}"),
        ("Operating profit", f"{op.sum():,.0f}"), ("Closing cash", f"{pnl['Closing cash'].iloc[-1]:,.0f}")]
for j, (k, v) in enumerate(kpis):
    fig.text(x0 + j * 0.135, 0.745, k, fontsize=10.5, color=MUTED)
    fig.text(x0 + j * 0.135, 0.70, v, fontsize=19, weight="bold", color=NAVY)

ch = fig.add_axes([x0 + 0.01, 0.36, 0.5, 0.29])
months = [p.strftime("%b") for p in pnl.index]
xs = range(len(months))
ch.bar([x - 0.2 for x in xs], pnl["Revenue"], 0.38, color=NAVY, label="Revenue")
ch.bar([x + 0.2 for x in xs], op, 0.38, color="#7FA3C8", label="Operating profit")
ch.set_xticks(list(xs), months); ch.legend(frameon=False, fontsize=9.5, loc="upper right")
ch.yaxis.set_major_formatter(lambda v, _: f"{v/1000:.0f}k")
for s in ("top", "right"): ch.spines[s].set_visible(False)
ch.tick_params(colors=MUTED, labelsize=9.5)

issues = recon[recon["status"] != "Matched"]
over = unpaid[unpaid["days_outstanding"] > 30]
fig.text(x0, 0.27, f"{len(recon)} bank lines checked  ·  {len(issues) + len(unpaid)} items flagged for review",
         fontsize=12.5, weight="bold", color=RED)
flags = [("Short payment", f"{issues[issues.status=='Amount mismatch'].iloc[0].matched_to} paid "
                           f"{-issues[issues.status=='Amount mismatch'].iloc[0].difference:,.0f} less than invoiced"),
         ("Duplicate debit", issues[issues.status == "Possible duplicate"].iloc[0].description.replace("PRLV ", "").title() + " charged twice"),
         ("Not in the books", f"{(issues.status=='Not in books').sum()} bank fee lines"),
         ("Overdue invoice", f"{over.iloc[0].invoice_id} · {over.iloc[0].customer} · {over.iloc[0].days_outstanding} days")]
for i, (k, v) in enumerate(flags):
    y = 0.215 - i * 0.042
    fig.text(x0, y, "●", fontsize=10, color=RED if i != 2 else "#B54708")
    fig.text(x0 + 0.018, y, k, fontsize=11, weight="bold", color="#344054")
    fig.text(x0 + 0.16, y, v, fontsize=11, color="#344054")

fig.savefig(b.HERE / "docs" / "preview.png", dpi=100)
print("docs/preview.png written")
