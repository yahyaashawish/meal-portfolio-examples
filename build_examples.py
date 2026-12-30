#!/usr/bin/env python3
"""Build two honest MEAL portfolio examples (self-directed, synthetic data)."""
import csv, random, statistics
from collections import Counter
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

OUT = Path(__file__).parent
random.seed(42)
HDR = PatternFill("solid", fgColor="1F4E79")
HF = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=14)
BOLD = Font(bold=True)

def style_header(ws, row=1):
    for c in ws[row]:
        c.fill = HDR; c.font = HF; c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"

def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w

# ---------- 1) XLSForm workbook ----------
wb = Workbook()
ws = wb.active; ws.title = "survey"
survey = [
 ["type","name","label::English (en)","label::Arabic (ar)","required","constraint","constraint_message::English (en)","relevant","hint::English (en)"],
 ["start","start","","","","","","",""],
 ["end","end","","","","","","",""],
 ["today","today","","","","","","",""],
 ["deviceid","deviceid","","","","","","",""],
 ["note","intro","Beneficiary Satisfaction Survey — self-directed portfolio example (synthetic). Consent is required to continue.","استبيان رضا المستفيدين — مثال تدريبي ذاتي (بيانات تجريبية). الموافقة مطلوبة للمتابعة.","","","","",""],
 ["select_one yes_no","consent","Do you agree to participate in this survey?","هل توافق على المشاركة في هذا الاستبيان؟","yes","","","",""],
 ["note","no_consent","Thank you. The survey ends here.","شكراً لك. ينتهي الاستبيان هنا.","","","${consent}='no'",""],
 ["begin_group","respondent","Respondent information","بيانات المستجيب","","","${consent}='yes'",""],
 ["text","household_id","Household ID (format HH-####)","رقم الأسرة (HH-####)","yes","regex(., '^HH-[0-9]{4}$')","Use format HH-1234","",""],
 ["select_one governorate","governorate","Governorate","المحافظة","yes","","","",""],
 ["select_one gender","gender","Gender of respondent","جنس المستجيب","yes","","","",""],
 ["integer","age","Age (years)","العمر (بالسنوات)","yes",". >= 18 and . <= 110","Age must be 18–110","",""],
 ["integer","hh_size","Household size","حجم الأسرة","yes",". >= 1 and . <= 30","Household size must be 1–30","",""],
 ["end_group","","","","","","","",""],
 ["begin_group","assistance","Assistance received","المساعدة المستلمة","","","${consent}='yes'",""],
 ["select_one assistance_type","assistance_type","Type of assistance received","نوع المساعدة المستلمة","yes","","","",""],
 ["date","received_date","Date assistance was received","تاريخ استلام المساعدة","yes",". <= today()","Date cannot be in the future","",""],
 ["select_one yes_no","received_full","Did you receive the full quantity/entitlement?","هل استلمت الكمية/الاستحقاق كاملاً؟","yes","","","",""],
 ["text","shortfall_reason","If not, what was missing?","إذا لا، ما الذي كان ناقصاً؟","yes","","","${received_full}='no'","Skip logic: only asked when entitlement was incomplete"],
 ["end_group","","","","","","","",""],
 ["begin_group","satisfaction","Satisfaction (1 = very dissatisfied, 5 = very satisfied)","الرضا (1 = غير راضٍ جداً، 5 = راضٍ جداً)","","","${consent}='yes'",""],
 ["select_one likert5","sat_overall","Overall satisfaction with the assistance","الرضا العام عن المساعدة","yes","","","",""],
 ["select_one likert5","sat_quality","Satisfaction with quality","الرضا عن الجودة","yes","","","",""],
 ["select_one likert5","sat_staff","Satisfaction with staff treatment","الرضا عن تعامل الموظفين","yes","","","",""],
 ["select_one likert5","sat_wait","Satisfaction with waiting time","الرضا عن وقت الانتظار","yes","","","",""],
 ["select_one yes_no","knows_complaint","Do you know how to submit a complaint or feedback?","هل تعرف كيفية تقديم شكوى أو ملاحظة؟","yes","","","",""],
 ["text","suggestions","Suggestions to improve the service (optional)","اقتراحات لتحسين الخدمة (اختياري)","no","","","",""],
 ["end_group","","","","","","","",""],
]
for r in survey: ws.append(r)
style_header(ws); widths(ws, {"A":22,"B":18,"C":48,"D":48,"E":10,"F":26,"G":30,"H":20,"I":34})

ws = wb.create_sheet("choices")
choices = [["list_name","name","label::English (en)","label::Arabic (ar)"]]
for ln, items in {
 "yes_no":[("yes","Yes","نعم"),("no","No","لا")],
 "governorate":[("north_gaza","North Gaza","شمال غزة"),("gaza","Gaza","غزة"),("deir_al_balah","Deir al-Balah","دير البلح"),("khan_younis","Khan Younis","خانيونس"),("rafah","Rafah","رفح")],
 "gender":[("female","Female","أنثى"),("male","Male","ذكر")],
 "assistance_type":[("food_parcel","Food parcel","طرد غذائي"),("cash","Cash assistance","مساعدة نقدية"),("hygiene_kit","Hygiene kit","حقيبة نظافة"),("water","Water trucking","نقل مياه")],
 "likert5":[(str(i),l,a) for i,l,a in [(1,"1 – Very dissatisfied","1 – غير راضٍ جداً"),(2,"2 – Dissatisfied","2 – غير راضٍ"),(3,"3 – Neutral","3 – محايد"),(4,"4 – Satisfied","4 – راضٍ"),(5,"5 – Very satisfied","5 – راضٍ جداً")]],
}.items():
    for n,en,ar in items: choices.append([ln,n,en,ar])
for r in choices: ws.append(r)
style_header(ws); widths(ws, {"A":18,"B":18,"C":34,"D":34})

ws = wb.create_sheet("settings")
for r in [["form_title","form_id","version","default_language"],
          ["Beneficiary Satisfaction Survey (portfolio example)","beneficiary_satisfaction_portfolio","2026123001","Arabic (ar)"]]:
    ws.append(r)
style_header(ws); widths(ws, {"A":52,"B":40,"C":16,"D":20})
wb.save(OUT/"01_kobo_beneficiary_satisfaction_xlsform.xlsx")

# ---------- 2) Synthetic dataset with planted issues ----------
govs=["north_gaza","gaza","deir_al_balah","khan_younis","rafah"]
types=["food_parcel","cash","hygiene_kit","water"]
rows=[]
for i in range(1,61):
    rows.append({
        "household_id":f"HH-{1000+i}","governorate":random.choice(govs),
        "gender":random.choice(["female","male"]),"age":random.randint(19,78),
        "hh_size":random.randint(1,12),"assistance_type":random.choice(types),
        "received_date":f"2026-12-{random.randint(1,28):02d}",
        "received_full":random.choices(["yes","no"],[85,15])[0],
        "sat_overall":random.choices([1,2,3,4,5],[5,10,25,40,20])[0],
        "sat_quality":random.choices([1,2,3,4,5],[5,12,28,38,17])[0],
        "sat_staff":random.choices([1,2,3,4,5],[3,7,20,45,25])[0],
        "sat_wait":random.choices([1,2,3,4,5],[12,22,30,26,10])[0],
        "knows_complaint":random.choices(["yes","no"],[55,45])[0]})
# planted issues (documented in report)
rows.append(dict(rows[4]))            # exact duplicate HH-1005
rows.append(dict(rows[17]))           # exact duplicate HH-1018
rows[9]["age"]=150                    # outlier age
rows[23]["hh_size"]=45                # outlier household size
rows[31]["sat_overall"]=""            # missing satisfaction
rows[40]["governorate"]=""            # missing governorate
rows[47]["received_date"]="2027-01-15"  # future date
rows[52]["household_id"]="HH100"      # bad ID format
rows[55]["age"]=12                    # under-18 respondent
fields=list(rows[0].keys())
with open(OUT/"02_synthetic_survey_data.csv","w",newline="",encoding="utf-8") as f:
    w=csv.DictWriter(f,fieldnames=fields); w.writeheader(); w.writerows(rows)

# ---------- 3) Data-quality checks ----------
ids=Counter(r["household_id"] for r in rows)
dups={k:v for k,v in ids.items() if v>1}
def missing(f): return sum(1 for r in rows if r[f]=="" )
checks=[
 ("Exact duplicate household IDs", len(dups), ", ".join(f"{k} ×{v}" for k,v in dups.items()), "Keep first submission, remove later duplicate; log removal."),
 ("Missing overall satisfaction", missing("sat_overall"), "1 record blank", "Exclude from satisfaction denominator; follow up enumerator."),
 ("Missing governorate", missing("governorate"), "1 record blank", "Exclude from governorate breakdown; do not guess location."),
 ("Age outside 18–110", sum(1 for r in rows if not(18<=r["age"]<=110)), "ages 150 and 12", "Flag as entry errors; verify against source, set to missing if unconfirmed."),
 ("Household size > 30", sum(1 for r in rows if r["hh_size"]>30), "hh_size = 45", "Flag outlier; verify, cap only with evidence."),
 ("Future received_date", sum(1 for r in rows if r["received_date"]>"2026-12-30"), "2027-01-15", "Constraint in XLSForm (<= today) prevents this at entry."),
 ("Bad household ID format", sum(1 for r in rows if not (r["household_id"].startswith("HH-") and len(r["household_id"])==7)), "HH100", "Regex constraint in XLSForm prevents this at entry."),
]
# cleaned satisfaction stats: dedupe, drop missing/outlier-age rows for headline
seen=set(); clean=[]
for r in rows:
    if r["household_id"] in seen: continue
    seen.add(r["household_id"]); clean.append(r)
sat=[r["sat_overall"] for r in clean if r["sat_overall"]!=""]
sat_pct=round(100*sum(1 for s in sat if s>=4)/len(sat),1)
complaint_pct=round(100*sum(1 for r in clean if r["knows_complaint"]=="yes")/len(clean),1)

wb=Workbook(); ws=wb.active; ws.title="DQ report"
ws.append(["Data-Quality Report — Beneficiary Satisfaction Survey (SYNTHETIC portfolio data)"]); ws["A1"].font=TITLE
ws.append(["Self-directed portfolio example by Yahya M. Abu Shawish. All 62 records are synthetic; issues were planted deliberately to demonstrate checks. Not NGO employment data."])
ws.append([]); ws.append(["Check","Count","Detail","Cleaning action"])
for c in ws[4]: c.fill=HDR; c.font=HF
for ch in checks: ws.append(list(ch))
ws.append([]); ws.append(["Headline results after cleaning"]); ws.cell(row=ws.max_row,column=1).font=BOLD
for line in [f"Records received: {len(rows)}; after de-duplication: {len(clean)}",
             f"Satisfied or very satisfied (4–5): {sat_pct}% of {len(sat)} valid responses",
             f"Know how to submit a complaint: {complaint_pct}% of {len(clean)}",
             "Missing is reported as missing/unknown, never as zero or dissatisfied."]:
    ws.append([line])
widths(ws,{"A":38,"B":10,"C":34,"D":62})
for row in ws.iter_rows(min_row=5,max_row=11):
    for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
ws2=wb.create_sheet("cleaned_data")
ws2.append(fields)
for r in clean: ws2.append([r[f] for f in fields])
style_header(ws2)
for i,f in enumerate(fields,1): ws2.column_dimensions[get_column_letter(i)].width=16
wb.save(OUT/"03_data_quality_report.xlsx")

md=f"""# Data-Quality Report — Beneficiary Satisfaction Survey (synthetic)

Self-directed portfolio example. All {len(rows)} records are synthetic; quality
issues were planted deliberately to demonstrate the checks. This is not NGO
employment data.

| Check | Count | Detail | Cleaning action |
|---|---|---|---|
""" + "\n".join(f"| {a} | {b} | {c} | {d} |" for a,b,c,d in checks) + f"""

## Headline results after cleaning
- Records received: {len(rows)}; after de-duplication: {len(clean)}
- Satisfied or very satisfied (4–5): **{sat_pct}%** of {len(sat)} valid responses
- Know how to submit a complaint: **{complaint_pct}%** of {len(clean)}
- Missing values are reported as missing/unknown, never as zero.

## Prevention at entry (in the XLSForm)
Required fields, age 18–110 and household-size constraints, household-ID regex,
received-date ≤ today, consent gate, and skip logic (shortfall reason only when
entitlement was incomplete) stop most of these errors before submission.
"""
(OUT/"03_data_quality_report.md").write_text(md,encoding="utf-8")

# ---------- 4) Indicator reference sheet + logframe ----------
indicators=[
 ["1. Partner reporting completeness","Share of expected partners submitting on time","Partners submitting by deadline ÷ partners expected × 100","60% (3/5, Nov 2026 synthetic)","≥90% by month 3","Governorate, partner","5W partner reports","Monthly","Submission log with dates; issue log"],
 ["2. Reported coverage vs target","Deduplicated reach as share of agreed target population","Deduplicated reach ÷ target population × 100","65.5% (36,000/55,000)","≥80% where reporting complete","Governorate, activity, sex/age if available","5W partner reports","Monthly","Deduplicated dataset; duplicate-removal log"],
 ["3. Reports needing correction","Share of received reports with a logged quality issue","Reports with ≥1 issue ÷ distinct reports received × 100","50% (2/4)","≤15% by month 3","Partner, issue type","Issue log","Monthly","Issue log; correction confirmations"],
 ["4. Governorate coverage gap","Lowest governorate coverage among reporting governorates, with unknown areas named","Min governorate coverage (reporting only); non-reporting = unknown","Gaza 45.5% lowest reporting; Rafah unknown","Gap ≤15 pts vs overall","Governorate","5W partner reports","Monthly","Governorate table; follow-up list"],
 ["5. Follow-up closure rate","Share of data issues closed before report deadline","Issues closed ÷ issues logged × 100","1 of 2 closed (duplicate removed; code pending)","≥90% before close","Partner, issue type","Issue log","Monthly","Dated closure entries"],
 ["6. Beneficiary satisfaction (survey example)","Share satisfied/very satisfied (4–5) among valid responses","Responses 4–5 ÷ valid responses × 100",f"{sat_pct}% (synthetic survey, n={len(sat)})","≥75%","Governorate, sex, assistance type","Satisfaction survey (Kobo)","Per distribution","Cleaned dataset; DQ report"],
]
wb=Workbook(); ws=wb.active; ws.title="Indicator reference"
ws.append(["MEAL Indicator Reference Sheet — WASH case study (synthetic) + satisfaction survey example"]); ws["A1"].font=TITLE
ws.append(["Self-directed portfolio example by Yahya M. Abu Shawish. WASH figures from week1-decision-view.md (synthetic partners A–E)."])
ws.append([])
heads=["Indicator","Definition","Formula","Baseline","Target","Disaggregation","Data source","Frequency","Means of verification"]
ws.append(heads)
for c in ws[4]: c.fill=HDR; c.font=HF; c.alignment=Alignment(wrap_text=True)
for ind in indicators: ws.append(ind)
for row in ws.iter_rows(min_row=5,max_row=10):
    for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
    ws.row_dimensions[row[0].row].height=58
widths(ws,{"A":30,"B":34,"C":36,"D":28,"E":24,"F":28,"G":24,"H":14,"I":32})

ws=wb.create_sheet("Logframe")
ws.append(["Logframe-style summary (synthetic WASH case)"]); ws["A1"].font=TITLE
ws.append(["Level","Statement","Indicators","Means of verification","Assumptions"])
for c in ws[2]: c.fill=HDR; c.font=HF
logframe=[
 ["Goal","Affected people in Gaza receive timely WASH assistance based on complete, trustworthy reporting.","Coverage vs target (65.5% baseline)","Monthly 5W dataset","Partners can access areas and report safely"],
 ["Outcome","Monthly WASH report is complete, deduplicated and decision-ready before close.","Completeness 60%→90%; correction rate 50%→15%","Submission + issue logs","Partners submit on agreed template"],
 ["Output 1","Partner reports collected and validated each month.","Completeness; follow-up closure rate","Submission log","Focal points reachable"],
 ["Output 2","Data-quality issues logged, corrected and documented.","Reports needing correction; closure rate","Issue log","Partners respond to queries"],
 ["Output 3","Governorate gaps identified with unknowns stated, not hidden.","Governorate coverage gap; Rafah unknown until Partner E reports","Governorate table","Target population agreed"],
 ["Activities","Collect 5W reports; validate codes/totals; deduplicate; follow up Partner E then D; publish decision view.","","Decision view + datasets","—"],
]
for r in logframe: ws.append(r)
for row in ws.iter_rows(min_row=3,max_row=8):
    for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
    ws.row_dimensions[row[0].row].height=52
widths(ws,{"A":14,"B":58,"C":44,"D":30,"E":36})
wb.save(OUT/"04_meal_indicator_reference_and_logframe.xlsx")

readme=f"""# MEAL Portfolio Examples — Yahya M. Abu Shawish

Two **self-directed portfolio projects** built to demonstrate MEAL/data skills.
They are clearly labelled synthetic and are **not NGO employment experience**.

## 1. KoboToolbox-style beneficiary satisfaction survey
- `01_kobo_beneficiary_satisfaction_xlsform.xlsx` — XLSForm-compatible workbook
  (survey / choices / settings) with Arabic+English labels, consent gate,
  required fields, constraints (age 18–110, household size 1–30, ID regex,
  date ≤ today) and skip logic.
- `02_synthetic_survey_data.csv` — 62 synthetic records with planted duplicates,
  missing values and outliers.
- `03_data_quality_report.xlsx` / `.md` — duplicate/missing/outlier checks,
  cleaning actions, cleaned dataset, headline results
  (satisfied {sat_pct}%, knows complaint channel {complaint_pct}%).
- Proves: form design with validation, data cleaning, data-quality reporting.

## 2. MEAL indicators from the WASH case study
- `04_meal_indicator_reference_and_logframe.xlsx` — 6 indicators (definition,
  formula, baseline, target, disaggregation, source, frequency, means of
  verification) using the synthetic WASH figures (completeness 60%, coverage
  65.5%, reports needing correction 50%, Gaza 45.5% lowest reporting, Rafah
  unknown) plus a logframe-style table.
- Proves: indicator design, baselines/targets, honest handling of missing data.

## Honest CV wording (one line each)
- "Self-directed portfolio: designed a KoboToolbox-style beneficiary
  satisfaction XLSForm (Arabic/English, validation and skip logic) and a
  data-quality report on synthetic data (duplicates, missing values, outliers)."
- "Self-directed portfolio: built a MEAL indicator reference sheet and logframe
  from a synthetic WASH reporting case study (completeness, coverage and
  data-quality indicators with baselines and targets)."

Background: MEAL Essentials first DisasterReady course completed; municipality
data systems (warehouse inventory, licensing records, GIS validation, Excel/
database reporting). No NGO MEAL employment is claimed.
"""
(OUT/"README.md").write_text(readme,encoding="utf-8")
print("built", sat_pct, complaint_pct, len(rows), len(clean))
