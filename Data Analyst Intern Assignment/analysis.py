"""Job board applications: cleaning + three questions. Run: python analysis.py [path_to_csv]
Needs pandas, numpy, matplotlib. Outputs results.txt and chart_q1_hires_by_source.png."""
import sys, numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
path = sys.argv[1] if len(sys.argv) > 1 else "job-board-applications_1.csv"
out = []
def p(*a): out.append(" ".join(str(x) for x in a))

raw = pd.read_csv(path, dtype=str)
d = raw.drop_duplicates().copy()
p("rows raw", len(raw), "| exact duplicate rows dropped", len(raw)-len(d), "| final", len(d))
assert d.application_id.is_unique
d["work_mode"] = d.work_mode.str.strip().str.lower().str.replace("-", "_")
d["applied_on"] = pd.to_datetime(d.applied_on)
for c in ["stipend_inr_month","steps_done","days_to_first_reply"]: d[c] = pd.to_numeric(d[c])
for c in ["shortlisted","interviewed","hired"]: d[c] = (d[c].str.lower()=="yes").astype(int)
d["source"] = d.source.fillna("unknown")
d["paid"] = np.where(d.stipend_inr_month>0, "paid", "unpaid")
d["month"] = d.applied_on.dt.to_period("M").astype(str)
p("work_mode values", d.work_mode.unique().tolist(), "| missing source", (d.source=="unknown").sum())
p("funnel order violations (hired w/o interview, interview w/o shortlist):",
  ((d.hired==1)&(d.interviewed==0)).sum(), ((d.interviewed==1)&(d.shortlisted==0)).sum())
p("shortlisted with <4 steps:", ((d.shortlisted==1)&(d.steps_done<4)).sum(), "of", d.shortlisted.sum())

def ci(k, n):  # Wilson 95%
    ph=k/n; z=1.96; c=(ph+z*z/(2*n))/(1+z*z/n); h=z*np.sqrt(ph*(1-ph)/n+z*z/(4*n*n))/(1+z*z/n)
    return 100*(c-h), 100*(c+h)

# Q1
p("\n== Q1 hires per 100 applications by source (excl. unknown in ranking) ==")
g = d.groupby("source").hired.agg(["size","sum"]); g["per100"]=100*g["sum"]/g["size"]
g[["lo","hi"]] = [ci(k,n) for k,n in zip(g["sum"],g["size"])]
g = g.sort_values("per100", ascending=False); p(g.round(1).to_string())
t = d[d.source!="unknown"].pivot_table(index="role_category", columns="source", values="hired", aggfunc="mean")*100
n = d[d.source!="unknown"].pivot_table(index="role_category", columns="source", values="hired", aggfunc="size")
h = d[d.source!="unknown"].pivot_table(index="role_category", columns="source", values="hired", aggfunc="sum")
p("hires per 100 by role x source:\n"+t.round(1).to_string()); p("applications:\n"+n.to_string()); p("hires:\n"+h.to_string())
p("top source per role:", t.idxmax(axis=1).to_dict())

# Q2
p("\n== Q2 shortlist rate by finishing all 4 steps ==")
d["all4"] = np.where(d.steps_done==4, "all 4", "fewer")
q = d.groupby("all4").shortlisted.agg(["size","sum"]); q["rate"]=100*q["sum"]/q["size"]; p(q.round(1).to_string())
a,b = q.loc["all 4","rate"], q.loc["fewer","rate"]
p(f"gap {a-b:.1f} pts, ratio {a/b:.1f}x")
k1,n1,k0,n0 = q.loc["all 4","sum"],q.loc["all 4","size"],q.loc["fewer","sum"],q.loc["fewer","size"]
se=np.sqrt(k1/n1*(1-k1/n1)/n1+k0/n0*(1-k0/n0)/n0); p(f"gap 95% CI {100*(k1/n1-k0/n0-1.96*se):.1f} to {100*(k1/n1-k0/n0+1.96*se):.1f} pts")
p("by steps:", (d.groupby("steps_done").shortlisted.mean()*100).round(1).to_dict())
p("by role (all4 vs fewer):\n"+(d.pivot_table(index="role_category",columns="all4",values="shortlisted",aggfunc="mean")*100).round(1).to_string())
p("by paid:\n"+(d.pivot_table(index="paid",columns="all4",values="shortlisted",aggfunc="mean")*100).round(1).to_string())

# Q3
p("\n== Q3 reply speed paid vs unpaid ==")
d["noreply"] = d.days_to_first_reply.isna().astype(int)
r = d.groupby("paid").agg(n=("paid","size"), mean_days=("days_to_first_reply","mean"), median_days=("days_to_first_reply","median"),
    p90=("days_to_first_reply", lambda s: s.quantile(.9)), no_reply_pct=("noreply", lambda s: 100*s.mean())); p(r.round(2).to_string())
for grp in ["paid","unpaid"]:
    s=d[(d.paid==grp)&d.days_to_first_reply.notna()].days_to_first_reply
    p(grp, "replied within 3 days of those replied: %.0f%%" % (100*(s<=3).mean()))
pu=d[(d.paid=="paid")]; un=d[d.paid=="unpaid"]
k1,n1,k0,n0 = un.noreply.sum(),len(un),pu.noreply.sum(),len(pu)
se=np.sqrt(k1/n1*(1-k1/n1)/n1+k0/n0*(1-k0/n0)/n0); p(f"no-reply gap (unpaid-paid) {100*(k1/n1-k0/n0):.1f} pts, 95% CI {100*(k1/n1-k0/n0-1.96*se):.1f} to {100*(k1/n1-k0/n0+1.96*se):.1f}")
from math import erf
x=d.dropna(subset=["days_to_first_reply"]); A=x[x.paid=="paid"].days_to_first_reply; B=x[x.paid=="unpaid"].days_to_first_reply
rng=np.random.default_rng(0); bs=[np.median(rng.choice(B,len(B)))-np.median(rng.choice(A,len(A))) for _ in range(2000)]
p("median diff unpaid-paid (days) boot 95%:", np.percentile(bs,[2.5,97.5]).tolist(), "| mean diff CI approx:", round(B.mean()-A.mean(),2))
p("no-reply % by month and paid:\n"+(d.pivot_table(index="month",columns="paid",values="noreply",aggfunc="mean")*100).round(1).to_string())
p("no-reply % by work_mode:\n"+(d.groupby("work_mode").noreply.mean()*100).round(1).to_string())
p("no-reply % by steps_done:\n"+(d.groupby("steps_done").noreply.mean()*100).round(1).to_string())
p("share paid by role:\n"+(d.groupby("role_category").paid.apply(lambda s:(s=="paid").mean()*100)).round(0).to_string())
p("paid vs unpaid, mean reply days by role:\n"+d.pivot_table(index="role_category",columns="paid",values="days_to_first_reply",aggfunc="mean").round(2).to_string())
open("results.txt","w").write("\n".join(out)); print("\n".join(out))

# Chart (Q1)
gg = g.drop("unknown", errors="ignore").sort_values("per100")
fig, ax = plt.subplots(figsize=(8,4.4))
cols = ["#1F3A5F" if i>=len(gg)-2 else "#B8C4D6" for i in range(len(gg))]
ax.barh(gg.index, gg.per100, color=cols, xerr=[gg.per100-gg.lo, gg.hi-gg.per100], error_kw=dict(ecolor="#555", capsize=3, lw=1))
for i,(v,k,nn) in enumerate(zip(gg.per100, gg["sum"], gg["size"])): ax.text(gg.hi.iloc[i]+0.4, i, f"{v:.1f}   ({k} hires / {nn} applications)", va="center", fontsize=9)
ax.set_xlabel("Hires per 100 applications (line = 95% interval)"); ax.set_xlim(0, gg.hi.max()+9)
fig.suptitle("Referral and email bring the most hires per application", x=0.01, ha="left", fontsize=13, fontweight="bold")
ax.set_title("Applications Jul-Sep 2026. Referral and email overlap, so their order is not firm.", loc="left", fontsize=9, color="#555")
for s_ in ["top","right"]: ax.spines[s_].set_visible(False)
plt.tight_layout(); plt.savefig("chart_q1_hires_by_source.png", dpi=170)
