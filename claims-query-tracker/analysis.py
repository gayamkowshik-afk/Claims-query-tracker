"""
analysis.py
Repeats the dashboard logic in pandas (as a cross-check of the Excel formulas),
then writes:
    docs/insights_note.md       one-page findings and recommendations
    docs/knowledge_base.md      readable version of the knowledge base
    images/dashboard_summary.png  summary charts for the README

Run:  python analysis.py
"""
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

AS_OF = pd.Timestamp("2026-11-27")

cases = pd.read_csv("data/case_log.csv", parse_dates=["Date"])
sla_t = pd.read_csv("data/sla_targets.csv").set_index("Query Category")["SLA Target (hrs)"]
cb = pd.read_csv("data/callbacks.csv", parse_dates=["Callback Due Date"])

cases["Target"] = cases["Query Category"].map(sla_t)
cases["Created"] = pd.to_datetime(cases["Date"].dt.strftime("%Y-%m-%d") + " " + cases["Time"])


def sla_status(row):
    if pd.isna(row["Resolution Time (hrs)"]):
        elapsed = (AS_OF + pd.Timedelta(days=1) - row["Created"]).total_seconds() / 3600
        return "Breached" if elapsed > row["Target"] else "Open"
    return "Met" if row["Resolution Time (hrs)"] <= row["Target"] else "Breached"


cases["SLA"] = cases.apply(sla_status, axis=1)


def sla_pct(df):
    met, br = (df["SLA"] == "Met").sum(), (df["SLA"] == "Breached").sum()
    return met / (met + br) if (met + br) else float("nan")


total = len(cases)
overall_sla = sla_pct(cases)
avg_hrs = cases["Resolution Time (hrs)"].mean()
avg_csat = cases["CSAT (1-5)"].mean()
resolved = (cases["Status"] == "Resolved").sum()

# ---- category view
cat = cases.groupby("Query Category").apply(
    lambda g: pd.Series({"cases": len(g), "sla": sla_pct(g),
                         "hrs": g["Resolution Time (hrs)"].mean(),
                         "csat": g["CSAT (1-5)"].mean(),
                         "breaches": (g["SLA"] == "Breached").sum()}),
    include_groups=False).sort_values("cases", ascending=False)
cat["share"] = cat["cases"] / total

doc_cats = ["Missing Documents", "Document Upload Issue", "Re-submission Guidance"]
doc_share = cat.loc[doc_cats, "cases"].sum() / total
miss_n = int(cat.loc["Missing Documents", "cases"])
miss_share = cat.loc["Missing Documents", "share"]
top_breach = cat.sort_values("breaches", ascending=False).head(3)

# ---- channel
ch = cases.groupby("Channel").apply(
    lambda g: pd.Series({"sla": sla_pct(g), "hrs": g["Resolution Time (hrs)"].mean(),
                         "csat": g["CSAT (1-5)"].mean(), "n": len(g)}), include_groups=False)

# ---- agents
ag = cases.groupby("Assigned Agent").apply(
    lambda g: pd.Series({"n": len(g), "sla": sla_pct(g),
                         "hrs": g["Resolution Time (hrs)"].mean(),
                         "csat": g["CSAT (1-5)"].mean()}), include_groups=False).sort_values("sla")
newj = cases[cases["Assigned Agent"] == "Vikram Joshi"]
v_early = sla_pct(newj[newj["Date"] < "2026-11-02"])
v_late = sla_pct(newj[newj["Date"] >= "2026-11-02"])

# ---- CSAT by SLA outcome
csat_met = cases[cases["SLA"] == "Met"]["CSAT (1-5)"].mean()
csat_br = cases[cases["SLA"] == "Breached"]["CSAT (1-5)"].mean()

# ---- day of week
dow = cases.groupby(cases["Date"].dt.dayofweek).size()
mon_share = dow.loc[0] / total
avg_other = dow.loc[1:4].mean()

# ---- call-backs
pend = (cb["Status"] == "Pending").sum()
overdue = ((cb["Status"] == "Pending") & (cb["Callback Due Date"] < AS_OF)).sum()
due_today = ((cb["Status"] == "Pending") & (cb["Callback Due Date"] == AS_OF)).sum()

# ---------------------------------------------------------------------
# insights note
# ---------------------------------------------------------------------
scenario_cut = 0.30
saved = round(miss_n * scenario_cut)
note = f"""# Insights Note: Claims Query Tracker

*Based on {total} simulated cases (01-Sep to 27-Nov-2026). The data is made up, so treat the numbers as a demonstration of method, not as findings about a real insurer.*

## Headline numbers
- **{total} cases**, {resolved} resolved ({resolved / total:.1%}).
- **SLA compliance {overall_sla:.1%}**, average handling time **{avg_hrs:.1f} hrs**, average CSAT **{avg_csat:.2f} / 5**.
- **{pend} call-backs pending, {overdue} of them already overdue.**

## What the data says
1. **Documents are the biggest avoidable driver.** Missing Documents alone is {miss_share:.0%} of all queries ({miss_n} cases), level with plain status enquiries. Add Document Upload Issue and Re-submission Guidance and document-related queries reach **{doc_share:.0%}** of volume.
2. **Email is slower and less liked than calls.** SLA met on email is {ch.loc['Email', 'sla']:.1%} vs {ch.loc['Call', 'sla']:.1%} on calls; average handling is {ch.loc['Email', 'hrs']:.1f} hrs vs {ch.loc['Call', 'hrs']:.1f} hrs; CSAT is {ch.loc['Email', 'csat']:.2f} vs {ch.loc['Call', 'csat']:.2f}.
3. **A missed SLA costs about {csat_met - csat_br:.1f} CSAT points.** Customers whose case met SLA rate us {csat_met:.2f} on average; breached cases get {csat_br:.2f}.
4. **Most breaches sit in the high-volume categories.** {top_breach.index[0]} ({int(top_breach.iloc[0]['breaches'])} breaches), {top_breach.index[1]} ({int(top_breach.iloc[1]['breaches'])}) and {top_breach.index[2]} ({int(top_breach.iloc[2]['breaches'])}) lead the breach count. Small categories such as Garage Query have a lower SLA % but too few cases to act on.
5. **Onboarding shows up in the numbers.** The newest agent (Vikram Joshi) met SLA on {v_early:.0%} of cases before 2-Nov and {v_late:.0%} after, so the learning curve is real and short. Karan Patel is the lowest of the experienced agents ({ag.loc['Karan Patel', 'sla']:.0%}); a bigger share of his cases are dependency-heavy (missing documents, reimbursement), so check case mix before judging.
6. **Mondays are the busiest day.** Monday takes {mon_share:.0%} of weekly volume, about {dow.loc[0] / avg_other:.1f}x a typical Tue to Thu... see staffing note below.

## Recommendations
1. **Send a pre-submission checklist** (by SMS and email at claim registration) for each claim type. If this cut Missing Documents queries by {scenario_cut:.0%} (an assumption, not a measured result), it would remove about {saved} cases, around {saved / total:.0%} of volume.
2. **Add a "document received" status** in the tracker so agents can answer "did you get my documents" in one look.
3. **Set an email first-response template** and a 4-hour review for email tickets, since email carries most of the SLA gap.
4. **Pair new joiners** with a buddy for the first 4 weeks and give them the Knowledge Base scripts.
5. **Staff up on Mondays** and clear call-backs due the same day first thing in the morning.
6. **Close the {overdue} overdue call-backs** before the end of the day; each one is a customer already waiting longer than promised.

## Limits of this analysis
Simulated data, calendar-hour SLAs (no business-hours calendar), CSAT only on about 70% of resolved cases, and no link yet between call-back outcome and final CSAT.
"""
# tidy the Monday point so it reads cleanly
note = note.replace(
    f"about {dow.loc[0] / avg_other:.1f}x a typical Tue to Thu... see staffing note below.",
    f"about {dow.loc[0] / avg_other:.1f}x the average Tuesday to Friday.")
note = note.replace(f"Monday takes {mon_share:.0%} of weekly volume",
                    f"Monday takes {mon_share:.0%} of all cases")
open("docs/insights_note.md", "w", encoding="utf-8").write(note)

# ---------------------------------------------------------------------
# readable knowledge base
# ---------------------------------------------------------------------
kb = pd.read_csv("data/knowledge_base.csv")
lines = ["# Knowledge Base: Common Claim Issues\n",
         "Used by agents to diagnose a query and give step-by-step resolution. Simulated process, written for this project.\n"]
for _, r in kb.iterrows():
    lines += [f"## {r['KB ID']} {r['Query Category']} ({r['Applies To']})",
              f"**SLA target:** {sla_t[r['Query Category']]} hrs  ",
              f"**Customer might say:** {r['Typical Customer Words']}\n",
              "**Diagnosis questions**\n", r["Diagnosis Questions"].replace("\n", "\n"), "",
              "**Resolution steps**\n", r["Resolution Steps"].replace("\n", "\n"), "",
              f"**Alternative option to offer:** {r['Alternative Option To Offer']}  ",
              f"**Escalate if:** {r['Escalate If']}\n"]
open("docs/knowledge_base.md", "w", encoding="utf-8").write("\n".join(lines))

# ---------------------------------------------------------------------
# summary chart
# ---------------------------------------------------------------------
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9})
navy, grey, red = "#1F3864", "#A6A6A6", "#C0504D"
fig, axes = plt.subplots(2, 2, figsize=(13, 8.5))
fig.suptitle("Claims Query Tracker: summary (simulated data)", fontsize=14, fontweight="bold", color=navy)

c = cat.sort_values("cases")
axes[0, 0].barh(c.index, c["cases"], color=navy)
axes[0, 0].set_title("Cases by query category")
for y, v in enumerate(c["cases"]):
    axes[0, 0].text(v + 1, y, int(v), va="center", fontsize=8)

c2 = cat[cat["cases"] >= 15].sort_values("sla")
axes[0, 1].barh(c2.index, c2["sla"] * 100, color=[red if v < 0.85 else navy for v in c2["sla"]])
axes[0, 1].axvline(85, color=grey, ls="--", lw=1)
axes[0, 1].set_title("SLA met % (categories with 15+ cases, red = under 85%)")
axes[0, 1].set_xlim(50, 100)

wk = cases.copy()
wk["Week"] = wk["Date"] - pd.to_timedelta(wk["Date"].dt.dayofweek, unit="D")
wkg = wk.groupby("Week").apply(lambda g: pd.Series({"csat": g["CSAT (1-5)"].mean(), "sla": sla_pct(g) * 100}),
                               include_groups=False)
axes[1, 0].plot(wkg.index, wkg["sla"], marker="o", color=navy, label="SLA met %")
axes[1, 0].set_ylim(60, 100)
axes[1, 0].set_title("Weekly SLA % (line) and CSAT (grey bars, right axis)")
ax2 = axes[1, 0].twinx()
ax2.bar(wkg.index, wkg["csat"], width=4, color=grey, alpha=0.5)
ax2.set_ylim(1, 5)
axes[1, 0].set_zorder(ax2.get_zorder() + 1)
axes[1, 0].patch.set_visible(False)
axes[1, 0].tick_params(axis="x", rotation=30)

a = ag.sort_values("sla")
axes[1, 1].barh(a.index, a["sla"] * 100, color=[red if v < 0.85 else navy for v in a["sla"]])
axes[1, 1].axvline(85, color=grey, ls="--", lw=1)
axes[1, 1].set_xlim(50, 100)
axes[1, 1].set_title("SLA met % by agent")

for ax in axes.flat:
    ax.spines[["top", "right"]].set_visible(False)
ax2.spines[["top"]].set_visible(False)
plt.tight_layout(rect=[0, 0, 1, 0.96])
plt.savefig("images/dashboard_summary.png", dpi=130)

print(f"SLA {overall_sla:.1%} | avg hrs {avg_hrs:.1f} | CSAT {avg_csat:.2f} | docs share {doc_share:.0%}")
print("notes written")
