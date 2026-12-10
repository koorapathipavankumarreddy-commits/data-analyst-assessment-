"""Builds job-board-analysis.xlsx from the raw CSV. All result tables are live formulas on the Clean_Data sheet."""
import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter as L

raw = pd.read_csv("job-board-applications_1.csv", dtype=str)
d = raw.drop_duplicates().copy()
d["work_mode"] = d.work_mode.str.strip().str.lower().str.replace("-", "_")
d["applied_on"] = pd.to_datetime(d.applied_on)
for c in ["stipend_inr_month","steps_done","days_to_first_reply"]: d[c] = pd.to_numeric(d[c])
for c in ["shortlisted","interviewed","hired"]: d[c] = d[c].str.lower()
d["source"] = d.source.fillna("unknown")
d = d.sort_values("application_id").reset_index(drop=True)
N = len(d); last = N + 1

F = "Arial"
NAVY = "1F3A5F"; GREY = "F2F4F7"
hfont = Font(name=F, bold=True, color="FFFFFF", size=10); hfill = PatternFill("solid", fgColor=NAVY)
base = Font(name=F, size=10); bold = Font(name=F, size=10, bold=True)
inp = Font(name=F, size=10, color="0000FF")
thin = Side(style="thin", color="D0D5DD"); box = Border(top=thin, bottom=thin, left=thin, right=thin)

wb = Workbook()
def hdr(ws, row, cols, start=1):
    for i, t in enumerate(cols):
        c = ws.cell(row, start+i, t); c.font = hfont; c.fill = hfill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = box
def title(ws, text, sub=None):
    ws["A1"] = text; ws["A1"].font = Font(name=F, size=14, bold=True, color=NAVY)
    if sub: ws["A2"] = sub; ws["A2"].font = Font(name=F, size=9, italic=True, color="667085")
    ws.sheet_view.showGridLines = False
def body(ws, rng, fmt=None):
    for row in ws[rng]:
        for c in row:
            c.border = box
            if c.font == Font() or c.font.name != F: c.font = base
            if fmt: c.number_format = fmt

# ---------- Clean_Data ----------
cd = wb.active; cd.title = "Clean_Data"
cols = ["application_id","applied_on","role_category","work_mode","stipend_inr_month","source","steps_done",
        "shortlisted","interviewed","hired","days_to_first_reply","paid","all_4_steps","no_reply"]
hdr(cd, 1, cols)
for i, r in d.iterrows():
    x = i + 2
    vals = [r.application_id, r.applied_on.to_pydatetime(), r.role_category, r.work_mode, int(r.stipend_inr_month), r.source,
            int(r.steps_done), r.shortlisted, r.interviewed, r.hired,
            None if pd.isna(r.days_to_first_reply) else int(r.days_to_first_reply)]
    for j, v in enumerate(vals, 1): cd.cell(x, j, v)
    cd.cell(x, 12, f'=IF(E{x}>0,"paid","unpaid")')
    cd.cell(x, 13, f'=IF(G{x}=4,"yes","no")')
    cd.cell(x, 14, f'=IF(K{x}="","yes","no")')
    cd.cell(x, 2).number_format = "yyyy-mm-dd"
    for j in range(1, 15): cd.cell(x, j).font = base
cd.freeze_panes = "A2"; cd.auto_filter.ref = f"A1:N{last}"
for j, w in enumerate([14,12,14,11,12,10,10,11,11,8,14,9,11,10], 1): cd.column_dimensions[L(j)].width = w
cd.row_dimensions[1].height = 30
def R(col): return f"Clean_Data!${col}$2:${col}${last}"

# ---------- Q1 ----------
q1 = wb.create_sheet("Q1_Source"); title(q1, "Q1. Hires per 100 applications, by source",
    "Hires per 100 = hires / applications x 100. Interval is a 95% Wilson interval; wide because hires are few. Rates are compared across sources; counts per role and source are small.")
hdr(q1, 4, ["Source","Applications","Hires","Hires per 100","95% low","95% high"])
sources = ["referral","email","search","college","social"]
for i, s in enumerate(sources):
    r = 5 + i
    q1.cell(r,1,s); q1.cell(r,2,f'=COUNTIFS({R("F")},A{r})'); q1.cell(r,3,f'=COUNTIFS({R("F")},A{r},{R("J")},"yes")')
    q1.cell(r,4,f"=C{r}/B{r}*100")
    p = f"(C{r}/B{r})"; n = f"B{r}"
    q1.cell(r,5,f"=100*(({p}+1.96^2/(2*{n}))-1.96*SQRT({p}*(1-{p})/{n}+1.96^2/(4*{n}^2)))/(1+1.96^2/{n})")
    q1.cell(r,6,f"=100*(({p}+1.96^2/(2*{n}))+1.96*SQRT({p}*(1-{p})/{n}+1.96^2/(4*{n}^2)))/(1+1.96^2/{n})")
body(q1, "A5:F9"); 
for r in range(5,10):
    for c in (4,5,6): q1.cell(r,c).number_format = "0.0"
q1["A10"] = "unknown (blank source)"; q1["B10"] = f'=COUNTIFS({R("F")},"unknown")'; q1["C10"] = f'=COUNTIFS({R("F")},"unknown",{R("J")},"yes")'
q1["A11"] = "Total"; q1["B11"] = "=SUM(B5:B10)"; q1["C11"] = "=SUM(C5:C10)"; q1["D11"] = "=C11/B11*100"; q1["D11"].number_format = "0.0"
for r in (10,11):
    for c in range(1,7): q1.cell(r,c).font = bold if r==11 else base; q1.cell(r,c).border = box
q1["A12"] = "Unknown source is excluded from the ranking (15 rows, 0 hires)."; q1["A12"].font = Font(name=F,size=9,italic=True,color="667085")

roles = ["Software","Data","Design","Marketing","Finance","Operations"]
q1["A14"] = "Does it hold by role? Hires per 100 (hires behind each cell are in the table below)"; q1["A14"].font = bold
hdr(q1, 15, ["Role"]+sources+["Top source"])
for i, ro in enumerate(roles):
    r = 16+i; q1.cell(r,1,ro)
    for j, s in enumerate(sources):
        c = L(2+j)
        q1.cell(r,2+j,f'=COUNTIFS({R("C")},$A{r},{R("F")},{c}$15,{R("J")},"yes")/COUNTIFS({R("C")},$A{r},{R("F")},{c}$15)*100').number_format="0.0"
    q1.cell(r,7,f"=INDEX($B$15:$F$15,MATCH(MAX(B{r}:F{r}),B{r}:F{r},0))")
body(q1,"A16:G21")
q1["A23"] = "Hires behind each cell"; q1["A23"].font = bold
hdr(q1, 24, ["Role"]+sources)
for i, ro in enumerate(roles):
    r = 25+i; q1.cell(r,1,ro)
    for j, s in enumerate(sources):
        c = L(2+j); q1.cell(r,2+j,f'=COUNTIFS({R("C")},$A{r},{R("F")},{c}$24,{R("J")},"yes")')
body(q1,"A25:F30")
q1.column_dimensions["A"].width = 26
for c in "BCDEFG": q1.column_dimensions[c].width = 13
ch = BarChart(); ch.type = "bar"; ch.style = 10; ch.title = "Hires per 100 applications, by source"
ch.add_data(Reference(q1, min_col=4, min_row=4, max_row=9), titles_from_data=True); ch.set_categories(Reference(q1, min_col=1, min_row=5, max_row=9))
from openpyxl.chart.data_source import AxDataSource, StrRef
ch.series[0].cat = AxDataSource(strRef=StrRef(f="'Q1_Source'!$A$5:$A$9"))
ch.y_axis.axPos = "b"; ch.legend = None; ch.roundedCorners = False; ch.y_axis.title = "Hires per 100 applications"; ch.y_axis.title.overlay = False
ch.title.overlay = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.x_axis.scaling.orientation = "maxMin"
ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True; ch.dataLabels.showSerName = False; ch.dataLabels.showCatName = False; ch.dataLabels.showLegendKey = False; ch.dataLabels.showPercent = False;
ch.series[0].graphicalProperties.solidFill = NAVY; ch.height = 8; ch.width = 16; ch.gapWidth = 50
q1.add_chart(ch, "A34")

# ---------- Q2 ----------
q2 = wb.create_sheet("Q2_Steps"); title(q2, "Q2. Shortlist rate: all 4 steps vs fewer", "Shortlist rate = shortlisted / applications in the group.")
hdr(q2, 4, ["Group","Applications","Shortlisted","Shortlist rate"])
q2["A5"]="Finished all 4 steps"; q2["A6"]="Finished fewer"
q2["B5"]=f'=COUNTIFS({R("M")},"yes")'; q2["C5"]=f'=COUNTIFS({R("M")},"yes",{R("H")},"yes")'
q2["B6"]=f'=COUNTIFS({R("M")},"no")';  q2["C6"]=f'=COUNTIFS({R("M")},"no",{R("H")},"yes")'
for r in (5,6): q2[f"D{r}"]=f"=C{r}/B{r}"; q2[f"D{r}"].number_format="0.0%"
body(q2,"A5:D6"); 
for r in (5,6): q2[f"D{r}"].number_format="0.0%"
q2["A8"]="Gap (percentage points)"; q2["D8"]="=(D5-D6)*100"; q2["D8"].number_format="0.0"
q2["A9"]="Ratio (times as likely)"; q2["D9"]="=D5/D6"; q2["D9"].number_format='0.0"x"'
q2["A10"]="95% CI of gap, low (pts)"; q2["D10"]="=D8-1.96*SQRT(D5*(1-D5)/B5+D6*(1-D6)/B6)*100"; q2["D10"].number_format="0.0"
q2["A11"]="95% CI of gap, high (pts)"; q2["D11"]="=D8+1.96*SQRT(D5*(1-D5)/B5+D6*(1-D6)/B6)*100"; q2["D11"].number_format="0.0"
for r in range(8,12): q2[f"A{r}"].font=bold; q2[f"D{r}"].font=bold
q2["A13"]="By steps completed"; q2["A13"].font=bold
hdr(q2,14,["Steps done","Applications","Shortlisted","Shortlist rate"])
for k in range(5):
    r=15+k; q2.cell(r,1,k); q2.cell(r,2,f'=COUNTIFS({R("G")},A{r})'); q2.cell(r,3,f'=COUNTIFS({R("G")},A{r},{R("H")},"yes")')
    q2.cell(r,4,f"=C{r}/B{r}")
body(q2,"A15:D19")
for r in range(15,20): q2[f"D{r}"].number_format="0.0%"
q2["A21"]="By role: shortlist rate"; q2["A21"].font=bold
hdr(q2,22,["Role","All 4 steps","Fewer steps","Gap (pts)"])
for i,ro in enumerate(roles):
    r=23+i; q2.cell(r,1,ro)
    q2.cell(r,2,f'=COUNTIFS({R("C")},A{r},{R("M")},"yes",{R("H")},"yes")/COUNTIFS({R("C")},A{r},{R("M")},"yes")').number_format="0.0%"
    q2.cell(r,3,f'=COUNTIFS({R("C")},A{r},{R("M")},"no",{R("H")},"yes")/COUNTIFS({R("C")},A{r},{R("M")},"no")').number_format="0.0%"
    q2.cell(r,4,f"=(B{r}-C{r})*100").number_format="0.0"
body(q2,"A23:D28")
for r in range(23,29): q2[f"B{r}"].number_format="0.0%"; q2[f"C{r}"].number_format="0.0%"; q2[f"D{r}"].number_format="0.0"
q2.column_dimensions["A"].width=28
for c in "BCD": q2.column_dimensions[c].width=15

# ---------- Q3 ----------
q3 = wb.create_sheet("Q3_Reply"); title(q3,"Q3. Reply speed: paid vs unpaid roles","Paid = stipend above 0. Blank days_to_first_reply = no reply yet.")
hdr(q3,4,["Metric","Paid","Unpaid","Unpaid minus paid"])
rows = [("Applications", lambda g: f'=COUNTIFS({R("L")},"{g}")', "0"),
        ("Replied", lambda g: f'=COUNTIFS({R("L")},"{g}",{R("N")},"no")', "0"),
        ("No reply", lambda g: f'=COUNTIFS({R("L")},"{g}",{R("N")},"yes")', "0"),
        ("Share with no reply recorded", lambda g: None, "0.0%"),
        ("Mean days to first reply (replied only)", lambda g: f'=AVERAGEIFS({R("K")},{R("L")},"{g}")', "0.0"),
        ("Replied within 3 days (of replied only)", lambda g: f'=COUNTIFS({R("L")},"{g}",{R("K")},"<=3")/COUNTIFS({R("L")},"{g}",{R("N")},"no")', "0.0%")]
for i,(lab,fn,fmt) in enumerate(rows):
    r=5+i; q3.cell(r,1,lab)
    for j,g in enumerate(["paid","unpaid"]):
        col=2+j
        q3.cell(r,col, f"={L(col)}7/{L(col)}5" if lab.startswith("Share") else fn(g)).number_format=fmt
    if i>=3: q3.cell(r,4,f"=C{r}-B{r}").number_format = "0.0%" if "%" in fmt else fmt
q3["A11"]="Median days to first reply (replied only)"; q3["B11"]=3; q3["C11"]=7; q3["D11"]="=C11-B11"
for c in ("B11","C11"): q3[c].font=inp
q3["E11"]="Typed in (blue): median of the replied rows, computed in analysis.py"; q3["E11"].font=Font(name=F,size=9,italic=True,color="667085")
body(q3,"A5:D11")
for c in ("B11","C11"): q3[c].font=inp
q3["A13"]="95% CI of no-reply gap, low"; q3["D13"]="=(C8-B8-1.96*SQRT(B8*(1-B8)/B5+C8*(1-C8)/C5))"
q3["A14"]="95% CI of no-reply gap, high"; q3["D14"]="=(C8-B8+1.96*SQRT(B8*(1-B8)/B5+C8*(1-C8)/C5))"
for c in ("D13","D14"): q3[c].number_format="0.0%"
q3["A16"]="Does the gap hold? Share with no reply by month"; q3["A16"].font=bold
hdr(q3,17,["Month","Paid","Unpaid"])
for i,(lab,lo,hi) in enumerate([("July",'2026-07-01','2026-07-31'),("August",'2026-08-01','2026-08-31'),("September",'2026-09-01','2026-09-30')]):
    r=18+i; q3.cell(r,1,lab)
    a,b=pd.Timestamp(lo),pd.Timestamp(hi)
    for j,g in enumerate(["paid","unpaid"]):
        cond=f'{R("L")},"{g}",{R("B")},">="&DATE({a.year},{a.month},{a.day}),{R("B")},"<="&DATE({b.year},{b.month},{b.day})'
        q3.cell(r,2+j,f'=COUNTIFS({cond},{R("N")},"yes")/COUNTIFS({cond})').number_format="0.0%"
body(q3,"A18:C20")
for r in range(18,21):
    for c in (2,3): q3.cell(r,c).number_format="0.0%"
q3["A22"]="Mean days to reply by role"; q3["A22"].font=bold
hdr(q3,23,["Role","Paid","Unpaid"])
for i,ro in enumerate(roles):
    r=24+i; q3.cell(r,1,ro)
    for j,g in enumerate(["paid","unpaid"]):
        q3.cell(r,2+j,f'=AVERAGEIFS({R("K")},{R("C")},$A{r},{R("L")},"{g}")').number_format="0.0"
body(q3,"A24:C29")
for r in range(24,30):
    for c in (2,3): q3.cell(r,c).number_format="0.0"
q3.column_dimensions["A"].width=44
for c in "BCD": q3.column_dimensions[c].width=16

# ---------- Cleaning log ----------
cl = wb.create_sheet("Cleaning_Log"); title(cl,"What I checked and fixed")
hdr(cl,3,["Issue","Found","Action"])
log=[("Exact duplicate rows",f"{len(raw)-N} rows (6 ids appeared twice)","Dropped; 1,206 rows became 1,200"),
("work_mode inconsistent casing","9 rows (On-site, Hybrid, Remote)","Lower-cased and standardised to on_site / hybrid / remote"),
("Missing source","15 rows","Labelled 'unknown'; kept in totals, excluded from source ranking"),
("Blank days_to_first_reply","234 rows after removing duplicates","Kept blank; treated as no reply yet. No-reply rate is similar in July, August and September, so late applicants are not the cause"),
("Stipend values","None negative or odd; 0 = unpaid","Paid = stipend > 0"),
("Dates","All valid, 1 Jul to 30 Sep 2026","No change"),
("Funnel order (hired > interviewed > shortlisted)","0 violations","No change"),
("Shortlisted with fewer than 4 steps","74 of 269 shortlists","Kept, flagged. Worth asking how steps are logged"),
("Outliers in reply days","Max 32 days","Kept; medians reported so they do not distort")]
for i,row in enumerate(log):
    for j,v in enumerate(row): c=cl.cell(4+i,1+j,v); c.font=base; c.border=box; c.alignment=Alignment(wrap_text=True,vertical="top")
for c,w in zip("ABC",[42,40,70]): cl.column_dimensions[c].width=w

# ---------- Summary ----------
sm = wb.create_sheet("Summary",0); title(sm,"Job board applications, Jul-Sep 2026: three answers","1,200 applications after cleaning. Numbers on this page are linked to the analysis sheets.")
hdr(sm,4,["Question","Answer","Key number"])
S=[("Q1 Best source for hires","Referral has the highest rate, then email. Social and college are lowest. Referral is clearly above social and college; email is clearly above social but only borderline above college. By role the leader changes, but each role and source group has at most 7 hires (24 of 30 groups have 3 or fewer), so the role split is not reliable.","=Q1_Source!D5"),
("Q2 Shortlist, all 4 steps vs fewer","Yes. Applicants who finish all 4 steps are shortlisted far more often, in every role. This is an association, not proof of cause.","=Q2_Steps!D8"),
("Q3 Reply gap, paid vs unpaid","Among applications that got a reply, paid roles reply about 4 days faster. Far fewer paid applications have no reply recorded (blank means no reply yet, not proven never). Reply times differ in every month and role. The no-reply gap is smallest in Design, so it is big enough to act on overall.","=Q3_Reply!D8")]
for i,(a,b,c) in enumerate(S):
    r=5+i; sm.cell(r,1,a); sm.cell(r,2,b); sm.cell(r,3,c)
    for j in (1,2,3): sm.cell(r,j).font=base; sm.cell(r,j).border=box; sm.cell(r,j).alignment=Alignment(wrap_text=True,vertical="top")
    sm.row_dimensions[r].height=48
sm["C5"].number_format='0.0" hires per 100"'; sm["C6"].number_format='0.0" pts higher"'; sm["C7"].number_format='0.0%" more with no reply"'
sm["C7"]="=Q3_Reply!D8*100"; sm["C7"].number_format='0.0" pts more with no reply"'
sm["A9"]="Recommendation"; sm["A9"].font=bold; sm["A9"].alignment=Alignment(vertical="top")
sm["B9"]="Next month, ask employers of unpaid roles to reply within 5 days and compare no-reply rates with this quarter. Also test referral and email promotion for Design and Marketing."; sm["B9"].font=base; sm["B9"].alignment=Alignment(wrap_text=True,vertical="top"); sm.row_dimensions[9].height=36
sm["A11"]="Do not trust"; sm["A11"].font=bold; sm["A11"].alignment=Alignment(vertical="top")
sm["B11"]="Only 64 hires, so source and role splits are fragile. No reply may sometimes be missing data, and reply times cover only applications that got a reply. 74 shortlisted applicants show fewer than 4 steps. 15 applications have no source. 6 duplicate rows were removed."; sm["B11"].font=base; sm["B11"].alignment=Alignment(wrap_text=True,vertical="top"); sm.row_dimensions[11].height=48
yl=PatternFill("solid",fgColor="FFF2CC")
pass
sm["A13"]="Sheets: Q1_Source, Q2_Steps, Q3_Reply, Cleaning_Log, Clean_Data. Blue = typed-in value, black = formula. Rerun: analysis.py and build_workbook.py."; sm["A13"].font=Font(name=F,size=9,italic=True,color="667085")
sm.column_dimensions["A"].width=34; sm.column_dimensions["B"].width=80; sm.column_dimensions["C"].width=26
wb.move_sheet("Clean_Data", offset=len(wb.sheetnames)-1-wb.sheetnames.index("Clean_Data"))
for w in wb.worksheets:
    w.page_setup.orientation="landscape"; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=0
    w.sheet_properties.pageSetUpPr = __import__("openpyxl").worksheet.properties.PageSetupProperties(fitToPage=True)
wb.active=0
wb.save("job-board-analysis.xlsx")
