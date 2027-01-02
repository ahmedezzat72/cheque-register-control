#!/usr/bin/env python3
"""Tests for the cheque register & post-dated cheque control suite (SAMPLE).

Verifies: seed KPIs reconcile across web/Excel/CSV/preview/README, pure JS
logic executed via node (when available), CSV round-trip, workbook sheets /
formulas / validations / RTL / print setup, LibreOffice recalc of the
zero-difference checks (when available), responsive + no-CDN web markers,
and a forbidden-claims scan. v4: clearing forecast bucketing by expected
bank date, running net / projected balance / minimum, negative warning,
returned aging buckets and boundaries, replaced vs uncovered without
double counting, overdue follow-up flags, backup v4 + v3 migration,
forecast/aging export sheets, and no shadda in added Arabic. v4 custody
add-on: custody/handover parsing, deposit batches per bank/date with zero
diff, party risk bounce rate, duplicate numbers across banks, dark theme,
Home-first workbook with back-to-home links and guide last. v5:
cheque-book/leaf inventory (used/void/remaining/next leaf/gaps, overlap
refusal), void register with approver different from preparer and leaf
consumption, bank statement line matching (matched/diff/unmatched, zero
check), stop-payment log (active/expired/closed), image reference note,
backup v5 with v3/v4 migration, 13-sheet workbook.
"""
import csv
import json
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES = []
CHECKS = 0
NOTES = []


def check(name, cond, detail=""):
    global CHECKS
    CHECKS += 1
    if cond:
        print(f"  ok  {name}")
    else:
        FAILURES.append(name)
        print(f"FAIL  {name} {detail}")


# Expected SAMPLE seed KPIs as of 26/12/2026
EXP = dict(recv_out=507250, recv_out_n=11, iss_out=208250, iss_out_n=6,
           net=299000, due_week=120050, due_week_n=4,
           overdue_not_dep=36500, overdue_not_dep_n=1,
           stale=121500, stale_n=2,
           bounced=112800, bounced_n=4, bounced_r=98600, bounced_i=14200,
           iss_due30=157150, iss_due30_n=4,
           cleared_r=210000, endorsed=19500, cancelled_r=24900,
           cleared_i=175000, cancelled_i=11900,
           total_r=860250, total_i=409350, n_r=19, n_i=12)
AS_OF = date(2026, 12, 26)
OUT = {"received": {"received", "deposited"}, "issued": {"issued", "presented"}}

# ---------------------------------------------------------------- files exist
for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "cheque-register-control.xlsx"]:
    check(f"exists {f}", (ROOT / f).is_file())

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")
builder = (ROOT / "build_workbook.py").read_text(encoding="utf-8")

# ------------------------------------------------------------------ web seed
m = re.search(r"const SEED = (\{.*?\});\nconst KEY", html, re.S)
check("web SEED JSON found", bool(m))
seed = json.loads(m.group(1)) if m else {"cheques": []}
cheques = seed["cheques"]
check("web as-of", seed.get("asOf") == "2026-12-26")
check("web counts", len([c for c in cheques if c["type"] == "received"]) == EXP["n_r"]
      and len([c for c in cheques if c["type"] == "issued"]) == EXP["n_i"])


def total(rows):
    return sum(c["amount"] for c in rows)


def outstanding(kind):
    return [c for c in cheques if c["type"] == kind and c["status"] in OUT[kind]]


def d(s):
    return date.fromisoformat(s)


check("received outstanding", total(outstanding("received")) == EXP["recv_out"]
      and len(outstanding("received")) == EXP["recv_out_n"])
check("issued outstanding", total(outstanding("issued")) == EXP["iss_out"]
      and len(outstanding("issued")) == EXP["iss_out_n"])
check("net cheque position",
      total(outstanding("received")) - total(outstanding("issued")) == EXP["net"])
due_week = [c for c in outstanding("received") if 0 <= (d(c["due"]) - AS_OF).days <= 7]
check("due this week", total(due_week) == EXP["due_week"] and len(due_week) == EXP["due_week_n"])
overdue = [c for c in cheques if c["type"] == "received" and c["status"] == "received"
           and d(c["due"]) < AS_OF]
check("overdue not deposited", total(overdue) == EXP["overdue_not_dep"]
      and len(overdue) == EXP["overdue_not_dep_n"])
stale = [c for c in cheques if c["type"] == "received" and c["status"] == "received"
         and (AS_OF - d(c["issue"])).days > 30]
check("stale undeposited >30d", total(stale) == EXP["stale"] and len(stale) == EXP["stale_n"])
bounced = [c for c in cheques if c["status"] == "bounced"]
check("bounced count+value", total(bounced) == EXP["bounced"] and len(bounced) == EXP["bounced_n"]
      and total([c for c in bounced if c["type"] == "received"]) == EXP["bounced_r"]
      and total([c for c in bounced if c["type"] == "issued"]) == EXP["bounced_i"])
iss30 = [c for c in outstanding("issued") if 0 <= (d(c["due"]) - AS_OF).days <= 30]
check("issued due next 30d", total(iss30) == EXP["iss_due30"] and len(iss30) == EXP["iss_due30_n"])

# lifecycle coverage + zero-difference identities (python re-implementation)
for kind, statuses, exp_total in [
        ("received", ["received", "deposited", "cleared", "bounced", "endorsed", "cancelled"],
         EXP["total_r"]),
        ("issued", ["issued", "presented", "cleared", "bounced", "cancelled"], EXP["total_i"])]:
    by_status = {s: total([c for c in cheques if c["type"] == kind and c["status"] == s])
                 for s in statuses}
    check(f"{kind} all lifecycle statuses present",
          all(any(c["type"] == kind and c["status"] == s for c in cheques) for s in statuses))
    check(f"{kind} zero-diff: sum by status = register total",
          sum(by_status.values()) == exp_total
          and total([c for c in cheques if c["type"] == kind]) == exp_total)
check("received cleared/endorsed/cancelled split",
      total([c for c in cheques if c["type"] == "received" and c["status"] == "cleared"]) == EXP["cleared_r"]
      and total([c for c in cheques if c["status"] == "endorsed"]) == EXP["endorsed"]
      and total([c for c in cheques if c["type"] == "received" and c["status"] == "cancelled"]) == EXP["cancelled_r"])
check("issued cleared/cancelled split",
      total([c for c in cheques if c["type"] == "issued" and c["status"] == "cleared"]) == EXP["cleared_i"]
      and total([c for c in cheques if c["type"] == "issued" and c["status"] == "cancelled"]) == EXP["cancelled_i"])
check("no duplicate cheque no+bank within a register",
      len({(c["type"], c["no"], c["bank"]) for c in cheques}) == len(cheques))
check("all amounts > 0 and due >= issue in seed",
      all(c["amount"] > 0 and d(c["due"]) >= d(c["issue"]) for c in cheques))
check("bounced replacement link pair exists",
      any(c["status"] == "bounced" and c["replacement"] for c in cheques)
      and any(c["note"].startswith("بديل عن الشيك المرتجع") for c in cheques))
check("every cheque has status date stamp", all(c["statusDate"] for c in cheques))

# maturity buckets reconcile to outstanding (python)
buckets = defaultdict(float)
for c in cheques:
    if c["status"] in OUT[c["type"]]:
        dd = (d(c["due"]) - AS_OF).days
        key = ("overdue" if dd < 0 else "w1" if dd <= 7 else "w2" if dd <= 14
               else "w3" if dd <= 21 else "w4" if dd <= 30 else "later")
        buckets[(c["type"], key)] += c["amount"]
check("maturity buckets sum to outstanding (zero-diff)",
      sum(v for (t, _), v in buckets.items() if t == "received") == EXP["recv_out"]
      and sum(v for (t, _), v in buckets.items() if t == "issued") == EXP["iss_out"]
      and buckets[("received", "overdue")] == 64500
      and buckets[("received", "w1")] == EXP["due_week"])

# ------------------------------------------------------------ web requirements
for token, label in [
    ('lang="ar" dir="rtl"', "Arabic RTL"),
    ("viewport-fit=cover", "viewport-fit"),
    ("env(safe-area-inset-top)", "safe-area"),
    ("overflow-x:auto", "tables scroll in wrapper"),
    ("overflow-x:hidden", "no horizontal page overflow"),
    ("min-height:44px", "touch targets >=44px"),
    ("font-size:16px", "input font 16px"),
    ("@media (max-width:1024px)", "breakpoint 1024"),
    ("@media (max-width:820px)", "breakpoint 820"),
    ("@media (max-width:768px)", "breakpoint 768"),
    ("@media (max-width:560px)", "breakpoint 560"),
    ("@media (max-width:390px)", "breakpoint 390"),
    ("@media (max-width:340px)", "breakpoint 340"),
    ("@media print", "print view"),
    ("localStorage", "localStorage persistence"),
    ("SAMPLE", "SAMPLE labelling"),
    ("https://ahmedezzat72.github.io/", "portfolio link"),
    ("https://github.com/ahmedezzat72", "GitHub link"),
    ("أحمد عزت أحمد", "author name"),
    ("مظهر للغير", "endorsement status"),
    ("مرتجع", "bounced status"),
    ("رقم الشيك البديل", "replacement link field"),
    ("المبلغ يجب أن يكون أكبر من صفر", "amount>0 validation"),
    ("تاريخ الاستحقاق قبل تاريخ الإصدار", "due<issue warning"),
    ("فريد على نفس البنك", "unique cheque per bank"),
    ("نقل الحالة للخطوة التالية", "status transition"),
    ("قائمة المتابعة", "attention list"),
    ("الاستحقاقات بالأسبوع", "maturity calendar"),
    ("فحوص التوازن (الفرق لازم صفر)", "zero-difference panel"),
]:
    check(f"web: {label}", token in html)
check("web: no external CDN / scripts / stylesheets",
      not re.search(r'<script[^>]+src=|<link[^>]+href="http|cdn\.', html, re.I))
check("web: zoom not disabled",
      "user-scalable=no" not in html and "maximum-scale" not in html)
check("web: honest scope (not banking/legal advice)",
      "ليست بيانات شيكات أو بنوك حقيقية" in html and "مشورة مصرفية أو قانونية" in html)
for token, label in [
    ("يبدأ فارغا", "empty start"), ("SAMPLE اختياري", "optional labelled SAMPLE"),
    ("للتأكيد النهائي اكتب: مسح", "wipe double confirmation"),
    ("معاينة الاستيراد", "import preview"), ("الأخطاء المرقمة", "numbered import errors"),
    ("تصدير Excel منسق", "formatted Excel export"), ("نسخة احتياطية JSON", "JSON backup"),
    ("استعادة JSON", "JSON restore"), ("دليل الاستخدام", "Arabic guide"),
    ("قائمة الاستحقاقات", "maturity print report"), ("تقرير الشيكات المرتجعة", "bounced report"),
    ("ملخص البنوك", "bank statements"), ("ملخص الأطراف", "party statements"),
    ("الإصدار 4 — 29/12/2026", "v4 version note"),
    ("توقعات حركة البنك من المقاصة", "clearing forecast section"),
    ("أعمار متابعة الشيكات المرتجعة", "returned aging section"),
    ("رصيد بنكي افتتاحي (يدخله المستخدم، اختياري)", "opening balance input"),
    ("موعد المتابعة القادم (اختياري)", "follow-up date field"),
    ("توقعات مبنية على التواريخ المتوقعة وليست ضمانا من البنك", "forecast not a guarantee"),
    ("أدنى رصيد متوقع", "lowest projected balance"),
    ("متابعة متأخرة عن موعدها", "overdue follow-up flag"),
    ("الحساب الوسيط للمقاصة", "clearing suspense"), ("غير مخصص", "unallocated"),
    ("سلسلة التظهير", "endorsement chain"), ("سلسلة استبدال", "replacement chain"),
    ("غير مضمونة الحفظ", "local data warning"),
    ("الإصدار 5 — 02/01/2027", "v5 version note"),
    ("دفاتر الشيكات والملغي وكشف البنك وايقاف الصرف", "v5 panel"),
    ("الورقة التالية", "next leaf"), ("فجوات غير مفسرة", "unexplained gaps"),
    ("معتمد الالغاء (مختلف عن المعد)", "void approver field"),
    ("تاريخ سطر كشف البنك", "statement date field"),
    ("غير مطابق بعد", "unmatched cleared"),
    ("تعليمة ايقاف صرف", "stop payment instruction"),
    ("مرجع صورة الشيك (نص فقط، بلا رفع)", "image reference note only"),
    ("حفظ دفتر الشيكات", "book form"),
    ("طباعة دفاتر وملغي وكشف وايقاف", "v5 print report"),
]:
    check(f"web v2: {label}", token in html)

# --------------------------------------------------------------- pure JS logic
pure = re.search(r"/\*PURE-START\*/(.*?)/\*PURE-END\*/", html, re.S)
check("pure JS section found", bool(pure))
node = shutil.which("node")
if node and pure:
    script = pure.group(1) + f"""
const SEED = {json.dumps(seed, ensure_ascii=False)};
const k = computeKpis(SEED.cheques, SEED.asOf);
const checks = zeroChecks(SEED.cheques);
const buckets = maturityBuckets(SEED.cheques, SEED.asOf);
const attn = attentionList(SEED.cheques, SEED.asOf);
const csv = toCsv(SEED.cheques);
const back = parseCsv(csv);
const roundTrip = back.length === SEED.cheques.length &&
  back.every((r,i)=> r.no===SEED.cheques[i].no && r.amount===SEED.cheques[i].amount &&
                     r.status===SEED.cheques[i].status && r.type===SEED.cheques[i].type);
const quoted = parseCsv(toCsv([{{id:"X",type:"received",no:"1",bank:"بنك, تجريبي",
  party:'شركة "النور"',issue:"2026-12-01",due:"2026-12-31",amount:100,
  invoice:"INV-1",status:"received",statusDate:"2026-12-01",note:"a,b",replacement:""}}]));
const bad = validateCheque({{type:"received",no:"884120",bank:"بنك الواحة",party:"س",
  issue:"2026-12-10",due:"2026-12-01",amount:0,status:"received"}}, SEED.cheques, null);
const arImport = rowsToCheques([
  ["النوع","رقم الشيك","البنك","الطرف","تاريخ الإصدار","تاريخ الاستحقاق","المبلغ","الحالة","البديل"],
  ["وارد","111","بنك أ","عميل أ","01/12/2026","31/12/2026","١٠٠٠","مستلم",""],
  ["صادر","111","بنك أ","مورد أ","2026-12-01","2027-01-15","500","مصدر",""],
  ["وارد","222","بنك ب","عميل ب","2026-12-10","2026-12-01","700","مستلم",""],
  ["وارد","333","بنك ب","عميل ج","2026-12-01","2027-02-01","900","مرتجع","444"]]);
const enImport = rowsToCheques([
  ["type","cheque_no","bank","party","issue_date","due_date","amount_egp","status"],
  ["issued","9001","Bank X","Supplier X","2026-12-01","2027-01-10","2500","issued"]]);
const backup = makeBackup(SEED.cheques, SEED.asOf);
const restored = validateBackup(JSON.parse(JSON.stringify(backup)));
const badBackup = validateBackup({{app:"other",cheques:[]}});
const excelXml = buildExcelXml(SEED.cheques, SEED.asOf);
const transitions = [canTransition("received","deposited"), canTransition("received","cleared"),
  canTransition("deposited","bounced"), canTransition("cleared","received"),
  canTransition("presented","cleared")];
const v3=v3Summary(SEED.cheques,SEED.asOf);
const overAlloc=validateCheque({{...SEED.cheques[0],id:"X2",no:"999999",allocation:"INV:999999"}},SEED.cheques,null);
const endo2=parseEndorsements("أ|توكيلي|2026-12-01|بدون ضمان;ب|تأميني|2026-12-02|مع ضمان");
const fcList=[
 {{id:"F1",type:"received",no:"1",bank:"ب",party:"ع",issue:"2026-12-01",due:"2027-01-10",amount:1000,status:"deposited",statusDate:"2026-12-20",clearingAccount:"وسيط",clearingDue:"2026-12-28"}},
 {{id:"F2",type:"received",no:"2",bank:"ب",party:"ع",issue:"2026-11-01",due:"2026-12-20",amount:500,status:"received",statusDate:"2026-11-01"}},
 {{id:"F3",type:"issued",no:"3",bank:"ب",party:"م",issue:"2026-12-01",due:"2027-01-01",amount:2000,status:"presented",statusDate:"2026-12-20",clearingAccount:"وسيط",clearingDue:"2026-12-27"}},
 {{id:"F4",type:"issued",no:"4",bank:"ب",party:"م",issue:"2026-12-01",due:"2027-03-01",amount:700,status:"issued",statusDate:"2026-12-01"}},
 {{id:"F5",type:"received",no:"5",bank:"ب",party:"ع",issue:"2026-11-01",due:"2026-12-28",amount:9999,status:"cleared",statusDate:"2026-12-28"}}];
const fcSynth=clearingForecast(fcList,"2026-12-26",{{horizon:30,openingBalance:100}});
const fcSeed30=clearingForecast(SEED.cheques,SEED.asOf,{{horizon:30,openingBalance:0}});
const fcSeed60=clearingForecast(SEED.cheques,SEED.asOf,{{horizon:60,openingBalance:0}});
const fcSeed90=clearingForecast(SEED.cheques,SEED.asOf,{{horizon:90,openingBalance:0}});
const ageDates=["2026-12-26","2026-12-19","2026-12-18","2026-11-26","2026-11-25","2026-10-27","2026-10-26"];
const ageList=ageDates.map((dt,i)=>({{id:"A"+i,type:"received",no:"A"+i,bank:"ب",party:"ع",
  issue:"2026-09-01",due:"2026-10-01",amount:(i+1)*10,status:"bounced",statusDate:dt,replacement:""}}));
const ageBounds=returnedAging(ageList,"2026-12-26");
const chainList=[
 {{id:"C1",type:"received",no:"100",bank:"ب",party:"ع",issue:"2026-10-01",due:"2026-11-01",amount:100,status:"bounced",statusDate:"2026-11-02",replacement:"101"}},
 {{id:"C2",type:"received",no:"101",bank:"ب",party:"ع",issue:"2026-11-03",due:"2026-12-01",amount:100,status:"bounced",statusDate:"2026-12-02",replacement:"102"}},
 {{id:"C3",type:"received",no:"102",bank:"ب",party:"ع",issue:"2026-12-03",due:"2027-01-03",amount:40,status:"received",statusDate:"2026-12-03",replacement:"101"}}];
const chainAging=returnedAging(chainList,"2026-12-26");
const agingSeed=returnedAging(SEED.cheques,SEED.asOf);
const backup4=makeBackup(SEED.cheques,SEED.asOf,12345);
const restored4=validateBackup(JSON.parse(JSON.stringify(backup4)));
const v3data=JSON.parse(JSON.stringify(backup4));
v3data.version=3; delete v3data.openingBalance;
v3data.cheques.forEach(c=>{{delete c.followUpDate;delete c.custody;delete c.handoverLog;delete c.depositBatch;delete c.depositDate;}});
const restored3=validateBackup(v3data);
const oldCsv=parseCsv("id,type,cheque_no,bank,party,issue_date,due_date,amount_egp,invoice_ref,status,status_date,follow_up_note,replacement_link,clearing_account,clearing_due,allocation,endorsement_chain\\nX,received,1,ب,ع,2026-12-01,2026-12-31,100,,received,2026-12-01,,,,,,\\n");
const custSeed=custodySummary(SEED.cheques);
const depSeed=depositBatches(SEED.cheques);
const riskSeed=partyRisk(SEED.cheques);
const dupSeed=duplicateNumbers(SEED.cheques);
const dupSynth=duplicateNumbers([
 {{id:"D1",type:"received",no:"100",bank:"بنك أ",party:"ع",amount:10,status:"received"}},
 {{id:"D2",type:"issued",no:"100",bank:"بنك ب",party:"م",amount:20,status:"issued"}},
 {{id:"D3",type:"received",no:"200",bank:"بنك أ",party:"ع",amount:30,status:"received"}}]);
const handOk=parseHandovers("24/12/2026|الخزنة|مندوب البنك|قسيمة;26/12/2026|مندوب البنك|البنك|");
const handBad=parseHandovers("2026-13-40|الخزنة|;ناقص");
const custWarn=validateCheque({{type:"received",no:"777001",bank:"بنك جديد",party:"ع",
  issue:"2026-12-01",due:"2026-12-31",amount:100,status:"received",statusDate:"2026-12-01"}},
  SEED.cheques,null);
const crossWarn=validateCheque({{type:"received",no:"884120",bank:"بنك مختلف تماما",party:"ع",
  issue:"2026-12-01",due:"2026-12-31",amount:100,status:"received",statusDate:"2026-12-01",
  custody:"خزنة"}},SEED.cheques,null);
const batchWarn=validateCheque({{type:"issued",no:"777002",bank:"بنك جديد",party:"م",
  issue:"2026-12-01",due:"2026-12-31",amount:100,status:"issued",statusDate:"2026-12-01",
  depositBatch:"DEP-X"}},SEED.cheques,null);
const custodyImport=rowsToCheques([
  ["النوع","رقم الشيك","البنك","الطرف","تاريخ الإصدار","تاريخ الاستحقاق","المبلغ","الحالة","مكان الحفظ","رقم دفعة الايداع","تاريخ الايداع"],
  ["وارد","555","بنك أ","عميل أ","2026-12-01","2026-12-31","1000","مودع بالبنك","بنك أ","DEP-1","2026-12-24"],
  ["وارد","556","بنك أ","عميل ب","2026-12-01","2026-12-31","1000","مستلم","","","31/02/2026"]]);
const followImport=rowsToCheques([
  ["النوع","رقم الشيك","البنك","الطرف","تاريخ الإصدار","تاريخ الاستحقاق","المبلغ","الحالة","موعد المتابعة القادم"],
  ["وارد","777","بنك أ","عميل أ","2026-12-01","2026-12-31","1000","مرتجع","2026-12-20"]]);
const v5seed=v5Summary(SEED.cheques,SEED.chequeBooks,SEED.asOf);
const gapBook=chequeBookSummary(
  [{{id:"B1",code:"B1",bank:"بنك أ",first:"000101",last:"000110",receivedDate:"2026-12-01",custodian:"خزنة"}}],
  [{{id:"G1",type:"issued",no:"000101",bank:"بنك أ",party:"م",amount:10,status:"issued"}},
   {{id:"G2",type:"issued",no:"000103",bank:"بنك أ",party:"م",amount:20,status:"cancelled"}},
   {{id:"G3",type:"issued",no:"000999",bank:"بنك أ",party:"م",amount:30,status:"issued"}}]);
const overlapBook=validateBook({{code:"B2",bank:"بنك الواحة",first:"500120",last:"500140"}},
  SEED.chequeBooks,null);
const badRangeBook=validateBook({{code:"B3",bank:"بنك أ",first:"200",last:"100",custodian:"خ"}},[],null);
const samePerson=validateCheque({{type:"issued",no:"777003",bank:"بنك جديد",party:"م",
  issue:"2026-12-01",due:"2026-12-31",amount:100,status:"cancelled",statusDate:"2026-12-02",
  preparedBy:"احمد",voidReason:"خطا",voidApprover:"احمد"}},SEED.cheques,null);
const stopNoReason=validateCheque({{type:"issued",no:"777004",bank:"بنك جديد",party:"م",
  issue:"2026-12-01",due:"2027-01-31",amount:100,status:"issued",statusDate:"2026-12-01",
  stopDate:"2026-12-23"}},SEED.cheques,null);
const stopSynth=stopPayments([
  {{id:"S1",type:"issued",no:"1",bank:"ب",party:"م",amount:10,status:"issued",
    stopDate:"2026-12-01",stopUntil:"2026-12-20",stopReason:"فقدان"}},
  {{id:"S2",type:"issued",no:"2",bank:"ب",party:"م",amount:20,status:"cleared",
    stopDate:"2026-12-01",stopUntil:"2027-02-01",stopReason:"فقدان"}}],"2026-12-26");
const stmtSynth=statementMatching([
  {{id:"M1",type:"received",no:"1",bank:"ب",party:"ع",amount:100,status:"cleared",
    statusDate:"2026-12-10",statementDate:"2026-12-10",statementAmount:100}},
  {{id:"M2",type:"issued",no:"2",bank:"ب",party:"م",amount:200,status:"cleared",
    statusDate:"2026-12-11",statementDate:"2026-12-11",statementAmount:190}},
  {{id:"M3",type:"issued",no:"3",bank:"ب",party:"م",amount:300,status:"cleared",
    statusDate:"2026-12-12"}}]);
const backup5=makeBackup(SEED.cheques,SEED.asOf,0,SEED.chequeBooks);
const restored5=validateBackup(JSON.parse(JSON.stringify(backup5)));
const v4data=JSON.parse(JSON.stringify(backup5));
v4data.version=4; delete v4data.chequeBooks;
v4data.cheques.forEach(c=>{{["preparedBy","voidReason","voidApprover","statementDate",
  "statementAmount","stopDate","stopUntil","stopReason","stopReference","imageRef"]
  .forEach(k=>delete c[k]);}});
const restoredV4=validateBackup(v4data);
const v5Import=rowsToCheques([
  ["النوع","رقم الشيك","البنك","الطرف","تاريخ الإصدار","تاريخ الاستحقاق","المبلغ","الحالة","سبب الالغاء","معتمد الالغاء","المعد","تاريخ سطر كشف البنك"],
  ["صادر","600001","بنك أ","مورد أ","2026-12-01","2027-01-15","1000","ملغي","خطا في المبلغ","مدير","محاسب",""],
  ["وارد","600002","بنك أ","عميل أ","2026-12-01","2026-12-31","2000","محصل","","","","31/02/2026"]]);
console.log(JSON.stringify({{k,
  fcSynth:{{d0:fcSynth.daily[0],d1:fcSynth.daily[1],d2:fcSynth.daily[2],w0:fcSynth.weekly[0],
    totalIn:fcSynth.totalIn,totalOut:fcSynth.totalOut,totalNet:fcSynth.totalNet,
    finalProjected:fcSynth.finalProjected,minProjected:fcSynth.minProjected,
    minDate:fcSynth.minDate,negative:fcSynth.negative,
    firstNegativeDate:fcSynth.firstNegativeDate,beyondOut:fcSynth.beyondOut,
    overdueIn:fcSynth.overdueIn,
    expDep:expectedBankDate(fcList[0]),expRecv:expectedBankDate(fcList[1]),
    expCleared:expectedBankDate(fcList[4])}},
  fcSeed30:{{totalIn:fcSeed30.totalIn,totalOut:fcSeed30.totalOut,totalNet:fcSeed30.totalNet,
    minProjected:fcSeed30.minProjected,minDate:fcSeed30.minDate,negative:fcSeed30.negative,
    beyondIn:fcSeed30.beyondIn,beyondOut:fcSeed30.beyondOut,overdueIn:fcSeed30.overdueIn,
    weekly:fcSeed30.weekly.map(w=>[w.inflow,w.outflow,w.net,w.cumulativeNet])}},
  fcSeed60Net:fcSeed60.totalNet,
  fcSeed90:{{totalIn:fcSeed90.totalIn,totalOut:fcSeed90.totalOut,finalProjected:fcSeed90.finalProjected}},
  ageBounds:{{buckets:ageBounds.buckets.map(b=>[b.key,b.n,b.value]),
    ages:ageBounds.rows.map(r=>r.ageDays)}},
  chainAging:{{covered:chainAging.covered,uncovered:chainAging.uncovered,
    rows:chainAging.rows.map(r=>[r.cheque.no,r.covered,r.uncovered,r.replacementStatus])}},
  agingSeed:{{buckets:agingSeed.buckets.map(b=>[b.key,b.n,b.value,b.uncovered]),
    order:agingSeed.rows.map(r=>r.cheque.no),ages:agingSeed.rows.map(r=>r.ageDays),
    covered:agingSeed.covered,uncovered:agingSeed.uncovered,
    overdueN:agingSeed.overdueFollowUps.length}},
  attnFollow:attn.filter(a=>a.text.includes("متابعة متأخرة")).length,
  backup4Version:backup4.version,restored4Opening:restored4.openingBalance,
  restored4Follow:(restored4.cheques.find(c=>c.id==="R-13")||{{}}).followUpDate,
  restored3Ok:restored3.ok,restored3Opening:restored3.openingBalance,
  restored3Follow:(restored3.cheques.find(c=>c.id==="R-13")||{{}}).followUpDate,
  oldCsvFollow:oldCsv[0].followUpDate,
  followImport:{{n:followImport.cheques.length,
    follow:followImport.cheques[0]&&followImport.cheques[0].followUpDate}},
  custSeed:{{heldN:custSeed.heldN,heldTotal:custSeed.heldTotal,
    missingN:custSeed.missing.length,missingTotal:custSeed.missingTotal,
    missingNo:custSeed.missing[0]&&custSeed.missing[0].no,
    handovers:custSeed.handovers.length,
    locations:custSeed.locations.map(g=>[g.location,g.n,g.total])}},
  depSeed:{{batches:depSeed.batches.map(g=>[g.batch,g.bank,g.depositDate,g.n,g.total]),
    batchTotal:depSeed.batchTotal,eligibleTotal:depSeed.eligibleTotal,
    unbatchedTotal:depSeed.unbatchedTotal,diff:depSeed.diff}},
  riskTop:riskSeed.slice(0,3).map(g=>[g.party,g.type,g.open,g.bounced,
    g.bounceRate==null?null:Math.round(g.bounceRate*10)/10,g.exposure]),
  riskBarj:(()=>{{const g=riskSeed.find(x=>x.party==="شركة البرج للإلكترونيات");
    return g&&[g.open,g.bounced,g.settled,g.bounceRate,g.exposure];}})(),
  dupSeedN:dupSeed.length,dupSynth:dupSynth.map(d=>[d.no,d.banks.length]),
  handOk:handOk.entries.map(e=>[e.date,e.from,e.to]),handBadErr:handBad.errors.length,
  custWarn:custWarn.warnings,crossWarn:crossWarn.warnings,batchWarn:batchWarn.warnings,
  custodyImport:{{n:custodyImport.cheques.length,errors:custodyImport.errors,
    batch:custodyImport.cheques[0]&&custodyImport.cheques[0].depositBatch,
    depDate:custodyImport.cheques[0]&&custodyImport.cheques[0].depositDate,
    custody:custodyImport.cheques[0]&&custodyImport.cheques[0].custody}},
  restored3Custody:(restored3.cheques.find(c=>c.id==="R-01")||{{}}).custody,
  restored4Batch:(restored4.cheques.find(c=>c.id==="R-04")||{{}}).depositBatch,
  excelCustody:excelXml.includes("حيازة ودفعات وخطر"),
  excelBooks:buildExcelXml(SEED.cheques,SEED.asOf,0,SEED.chequeBooks)
    .includes("دفاتر وملغي وكشف وايقاف"),
  v5seed:{{books:v5seed.books.map(g=>[g.total,g.used,g.voided,g.remaining,
      g.nextLeaf,g.gaps.length,g.check]),
    outside:v5seed.outsideBook.length,
    voids:[v5seed.voids.n,v5seed.voids.total,v5seed.voids.completeN,
      v5seed.voids.leavesConsumed],
    stmt:[v5seed.statement.clearedN,v5seed.statement.clearedTotal,
      v5seed.statement.matchedN,v5seed.statement.matchedTotal,
      v5seed.statement.diffN,v5seed.statement.diffTotal,
      v5seed.statement.unmatchedN,v5seed.statement.unmatchedTotal,
      v5seed.statement.check],
    stops:[v5seed.stops.active.length,v5seed.stops.activeTotal,
      v5seed.stops.expired.length]}},
  gapBook:{{used:gapBook[0].used,voided:gapBook[0].voided,
    remaining:gapBook[0].remaining,nextLeaf:gapBook[0].nextLeaf,
    gaps:gapBook[0].gaps,check:gapBook[0].check}},
  overlapErr:overlapBook.errors.length,badRangeErr:badRangeBook.errors.length,
  samePersonErr:samePerson.errors,stopNoReasonErr:stopNoReason.errors,
  stopSynth:[stopSynth.expired.length,stopSynth.closed.length,stopSynth.active.length],
  stmtSynth:[stmtSynth.matchedN,stmtSynth.diffN,stmtSynth.diffTotal,
    stmtSynth.unmatchedN,stmtSynth.check],
  backup5Version:backup5.version,restored5Books:restored5.chequeBooks.length,
  restored5Stop:(restored5.cheques.find(c=>c.id==="I-08")||{{}}).stopReference,
  restoredV4Ok:restoredV4.ok,restoredV4Books:restoredV4.chequeBooks.length,
  restoredV4Void:(restoredV4.cheques.find(c=>c.id==="I-11")||{{}}).voidReason,
  v5Import:{{n:v5Import.cheques.length,errors:v5Import.errors,
    approver:v5Import.cheques[0]&&v5Import.cheques[0].voidApprover}},
  excelForecast:excelXml.includes("توقعات المقاصة"),
  excelAging:excelXml.includes("أعمار المرتجعة"),
  excelFilter:excelXml.includes("AutoFilter"),
  excelRtl:excelXml.includes("DisplayRightToLeft"),
  excelTotals:excelXml.includes("الإجمالي خلال 90 يوما"),v3clearR:v3.clearing.received,v3clearI:v3.clearing.issued,v3alloc:v3.allocated,v3unalloc:v3.unallocated,v3chains:v3.chains.map(c=>[c.original.no,c.covered,c.uncovered]),overAllocErr:overAlloc.errors.length,endo2:endo2.entries.map(e=>e.type), diffs:checks.map(c=>c.diff),
  bucketRecv:buckets.reduce((t,b)=>t+b.received,0),
  bucketIss:buckets.reduce((t,b)=>t+b.issued,0),
  attnHot:attn.filter(a=>a.level==="hot").length, attnTotal:attn.length,
  roundTrip, quotedBank:quoted[0].bank, quotedParty:quoted[0].party,
  badErrors:bad.errors.length, badWarnings:bad.warnings.length,
  arOk:arImport.cheques.length, arErrors:arImport.errors, arWarnings:arImport.warnings.length,
  enOk:enImport.cheques.length, restoredOk:restored.ok, restoredN:restored.cheques.length,
  badBackupOk:badBackup.ok, excelSheets:(excelXml.match(/<Worksheet /g)||[]).length,
  excelHasBounced:excelXml.includes("المرتجعة"), transitions,
  fmtD:fmtDate("2026-12-31"), parseDmy:parseDateLoose("31/12/2026"),
  parseIso:parseDateLoose("2026-12-31"), parseSerial:parseDateLoose(46023),
  parseBad:parseDateLoose("31/02/2026"),
  excelDateTime:excelXml.includes('ss:Type="DateTime">2026-')&&excelXml.includes('ss:Format="dd/mm/yyyy"'),
  excelNoIsoText:!excelXml.includes('ss:Type="String">2026-12-26'),
  csvDmy:csv.includes("/12/2026")&&!csv.includes("2026-12-"),
  rt:(()=>{{ const part=excelXml.split('<Worksheet ss:Name="الشيكات">')[1].split("</Worksheet>")[0];
    const rows=[...part.matchAll(/<Row[^>]*>(.*?)<\/Row>/g)].map(r=>
      [...r[1].matchAll(/<Data[^>]*>([^<]*)<\/Data>/g)].map(c=>c[1]
        .replace(/&quot;/g,'"').replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&amp;/g,"&")));
    const res=rowsToCheques(rows);
    const before=SEED.cheques.reduce((s,c)=>s+c.amount,0);
    const after=res.cheques.reduce((s,c)=>s+c.amount,0);
    const outB=SEED.cheques.filter(isOutstanding).reduce((s,c)=>s+(c.type==="received"?c.amount:-c.amount),0);
    const outA=res.cheques.filter(isOutstanding).reduce((s,c)=>s+(c.type==="received"?c.amount:-c.amount),0);
    return {{n:res.cheques.length,errors:res.errors,before,after,outB,outA,
      firstDue:(res.cheques.find(c=>c.no==="884120")||{{}}).due}}; }})()}}));
"""
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as fh:
        fh.write(script)
        js_path = fh.name
    out = subprocess.run([node, js_path], capture_output=True, text=True, timeout=60)
    check("node runs pure JS logic", out.returncode == 0, out.stderr[:300])
    if out.returncode == 0:
        res = json.loads(out.stdout.strip().splitlines()[-1])
        k = res["k"]
        check("JS KPIs match expected totals",
              k["recvOutstanding"] == EXP["recv_out"] and k["issOutstanding"] == EXP["iss_out"]
              and k["netPosition"] == EXP["net"] and k["dueThisWeek"] == EXP["due_week"]
              and k["overdueNotDeposited"] == EXP["overdue_not_dep"]
              and k["bouncedValue"] == EXP["bounced"] and k["bouncedN"] == EXP["bounced_n"]
              and k["issuedDue30"] == EXP["iss_due30"] and k["staleValue"] == EXP["stale"])
        check("JS zero-check diffs all 0.00", all(abs(x) < 0.005 for x in res["diffs"]),
              str(res["diffs"]))
        check("JS maturity buckets reconcile",
              res["bucketRecv"] == EXP["recv_out"] and res["bucketIss"] == EXP["iss_out"])
        check("JS attention list has hot items (bounced+overdue)",
              res["attnHot"] >= 4 and res["attnTotal"] > res["attnHot"], str(res))
        check("JS CSV round-trip", res["roundTrip"] is True)
        check("JS CSV quoted commas/quotes survive",
              res["quotedBank"] == "بنك, تجريبي" and res["quotedParty"] == 'شركة "النور"')
        check("JS validation: amount+due+duplicate are hard errors",
              res["badErrors"] >= 3, str(res))
        check("JS Arabic-header import: 2 valid, duplicate+due rows numbered errors",
              res["arOk"] == 2 and len(res["arErrors"]) == 2
              and all(e.startswith("صف ") for e in res["arErrors"]), str(res))
        check("JS import warnings kept (custody missing + replacement link)",
              res["arWarnings"] == 2, str(res))
        check("JS English-header import", res["enOk"] == 1, str(res))
        check("JS JSON backup/restore round-trip + foreign backup rejected",
              res["restoredOk"] is True and res["restoredN"] == len(cheques)
              and res["badBackupOk"] is False, str(res))
        check("JS formatted Excel export 10 sheets incl bounced + custody + books",
              res["excelSheets"] == 10 and res["excelHasBounced"] is True
              and res["excelCustody"] is True and res["excelBooks"] is True, str(res))
        fcs = res["fcSynth"]
        check("JS forecast expected date: clearingDue preferred, due fallback, cleared excluded",
              fcs["expDep"] == "2026-12-28" and fcs["expRecv"] == "2026-12-20"
              and fcs["expCleared"] == "" and fcs["totalIn"] == 1500, str(fcs))
        check("JS forecast overdue clamped to as-of day + beyond horizon separated",
              fcs["d0"]["inflow"] == 500 and fcs["overdueIn"] == 500
              and fcs["beyondOut"] == 700 and fcs["totalOut"] == 2000, str(fcs))
        check("JS forecast running net + projected balance + min balance date",
              fcs["d1"]["projectedBalance"] == -1400 and fcs["d2"]["cumulativeNet"] == -500
              and fcs["finalProjected"] == -400 and fcs["minProjected"] == -1400
              and fcs["minDate"] == "2026-12-27"
              and fcs["w0"]["net"] == -500 and fcs["w0"]["projectedBalance"] == -400, str(fcs))
        check("JS forecast negative warning logic",
              fcs["negative"] is True and fcs["firstNegativeDate"] == "2026-12-27"
              and res["fcSeed30"]["negative"] is False, str(fcs))
        check("JS seed forecast 30d totals/weekly/min/beyond reconcile to outstanding",
              res["fcSeed30"]["totalIn"] == 456050 and res["fcSeed30"]["totalOut"] == 128950
              and res["fcSeed30"]["totalNet"] == 327100
              and res["fcSeed30"]["minProjected"] == 36500
              and res["fcSeed30"]["minDate"] == "2026-12-26"
              and res["fcSeed30"]["beyondIn"] == 51200
              and res["fcSeed30"]["beyondOut"] == 79300
              and res["fcSeed30"]["weekly"][0] == [184550, 48550, 136000, 136000],
              str(res["fcSeed30"]))
        check("JS seed forecast 60/90d reach full outstanding net",
              res["fcSeed60Net"] == EXP["net"]
              and res["fcSeed90"] == {"totalIn": EXP["recv_out"],
                                      "totalOut": EXP["iss_out"],
                                      "finalProjected": EXP["net"]}, str(res["fcSeed90"]))
        check("JS returned aging bucket boundaries 0/7/8/30/31/60/61",
              res["ageBounds"]["buckets"] == [["0-7", 2, 30], ["8-30", 2, 70],
                                              ["31-60", 2, 110], ["61+", 1, 70]]
              and res["ageBounds"]["ages"] == [61, 60, 31, 30, 8, 7, 0],
              str(res["ageBounds"]))
        check("JS aging uncovered vs replaced, chain step not double counted",
              res["chainAging"]["covered"] == 40 and res["chainAging"]["uncovered"] == 60,
              str(res["chainAging"]))
        check("JS seed aging spans all buckets, oldest first, uncovered reconciles",
              res["agingSeed"]["buckets"] == [["0-7", 1, 14200, 14200],
                                              ["8-30", 1, 47000, 0],
                                              ["31-60", 1, 18600, 18600],
                                              ["61+", 1, 33000, 33000]]
              and res["agingSeed"]["order"] == ["221540", "771940", "330741", "500106"]
              and res["agingSeed"]["ages"] == [84, 34, 24, 5]
              and res["agingSeed"]["covered"] + res["agingSeed"]["uncovered"] == EXP["bounced"],
              str(res["agingSeed"]))
        check("JS overdue follow-ups flagged in attention list",
              res["attnFollow"] == 2 and res["agingSeed"]["overdueN"] == 2, str(res))
        check("JS backup v5 keeps opening balance + follow-up dates",
              res["backup4Version"] == 5 and res["restored4Opening"] == 12345
              and res["restored4Follow"] == "2026-12-10", str(res))
        check("JS backup v3 migration: restores, opening 0, follow-up blank",
              res["restored3Ok"] is True and res["restored3Opening"] == 0
              and res["restored3Follow"] == "", str(res))
        check("JS v5 SAMPLE book leaves used/void/remaining/next, zero check",
              res["v5seed"]["books"] == [[25, 11, 1, 13, "500113", 0, 0]]
              and res["v5seed"]["outside"] == 0, str(res["v5seed"]))
        check("JS v5 void register complete, leaf consumed",
              res["v5seed"]["voids"] == [2, 36800, 2, 1], str(res["v5seed"]))
        check("JS v5 statement matching matched/diff/unmatched, zero check",
              res["v5seed"]["stmt"] == [7, 385000, 5, 243500, 1, -50, 1, 45500, 0],
              str(res["v5seed"]))
        check("JS v5 active stop payment in SAMPLE",
              res["v5seed"]["stops"] == [1, 21300, 0], str(res["v5seed"]))
        check("JS book gaps: skipped leaf is unexplained gap, next leaf after gap",
              res["gapBook"] == {"used": 1, "voided": 1, "remaining": 8,
                                 "nextLeaf": "000102", "gaps": ["000102"], "check": 0},
              str(res["gapBook"]))
        check("JS book overlap + reversed range refused",
              res["overlapErr"] >= 1 and res["badRangeErr"] >= 1, str(res))
        check("JS void approver must differ from preparer (hard error)",
              any("يختلف عن معد" in e for e in res["samePersonErr"]), str(res))
        check("JS stop payment without reason refused",
              any("سبب ايقاف الصرف مطلوب" in e for e in res["stopNoReasonErr"]), str(res))
        check("JS stop states expired/closed/active",
              res["stopSynth"] == [1, 1, 0], str(res))
        check("JS statement synthetic matched/diff/unmatched zero check",
              res["stmtSynth"] == [1, 1, -10, 1, 0], str(res))
        check("JS backup v5 keeps books + stop reference",
              res["backup5Version"] == 5 and res["restored5Books"] == 1
              and res["restored5Stop"] == "STOP-S-01", str(res))
        check("JS backup v4 migration: restores, books empty, v5 fields blank",
              res["restoredV4Ok"] is True and res["restoredV4Books"] == 0
              and res["restoredV4Void"] == "", str(res))
        check("JS Arabic v5 import + numbered bad statement-date error",
              res["v5Import"]["n"] == 1 and len(res["v5Import"]["errors"]) == 1
              and res["v5Import"]["errors"][0].startswith("صف ")
              and res["v5Import"]["approver"] == "مدير", str(res["v5Import"]))
        check("JS old CSV without follow_up_date loads + Arabic follow-up import",
              res["oldCsvFollow"] == "" and res["followImport"] == {"n": 1, "follow": "2026-12-20"},
              str(res))
        check("JS export forecast+aging sheets with filters, RTL and totals",
              res["excelForecast"] and res["excelAging"] and res["excelFilter"]
              and res["excelRtl"] and res["excelTotals"], str(res))
        check("JS v3 clearing suspense totals", res["v3clearR"]==44400 and res["v3clearI"]==29800, str(res))
        check("JS v3 allocation + unallocated", res["v3alloc"]==232300 and res["v3unalloc"]==16000, str(res))
        check("JS v3 replacement chains no double count", res["v3chains"]==[["330741",47000,0],["221540",0,33000],["771940",0,18600],["500106",0,14200]], str(res))
        check("JS v3 over-allocation rejected + endorsement types", res["overAllocErr"]>=1 and len(res["endo2"])==2, str(res))
        check("JS custody summary: held, one missing SAMPLE, handovers, locations",
              res["custSeed"]["heldN"] == 11 and res["custSeed"]["heldTotal"] == EXP["recv_out"]
              and res["custSeed"]["missingN"] == 1
              and res["custSeed"]["missingTotal"] == 36500
              and res["custSeed"]["missingNo"] == "771902"
              and res["custSeed"]["handovers"] == 3, str(res["custSeed"]))
        check("JS deposit batches per bank/date, zero diff, unbatched separated",
              res["depSeed"]["batches"] == [["DEP-S-01", "بنك الشروق", "2026-12-24", 1, 28000],
                                            ["DEP-S-02", "بنك الرمال", "2026-12-26", 1, 16400]]
              and res["depSeed"]["batchTotal"] == 44400
              and res["depSeed"]["eligibleTotal"] == 254400
              and res["depSeed"]["unbatchedTotal"] == 210000
              and abs(res["depSeed"]["diff"]) < 0.005, str(res["depSeed"]))
        check("JS party risk exposure order + bounce rate of settled",
              res["riskBarj"] == [51200, 33000, 33000, 100, 84200]
              and res["riskTop"][0][5] >= res["riskTop"][1][5], str(res["riskTop"]))
        check("JS duplicate numbers across banks only (seed none, synthetic one)",
              res["dupSeedN"] == 0 and res["dupSynth"] == [["100", 2]], str(res))
        check("JS handover log parse + invalid entries rejected",
              res["handOk"] == [["2026-12-24", "الخزنة", "مندوب البنك"],
                                ["2026-12-26", "مندوب البنك", "البنك"]]
              and res["handBadErr"] >= 2, str(res))
        check("JS custody/cross-bank/batch warnings are warnings not errors",
              any("بلا مكان حفظ" in w for w in res["custWarn"])
              and any("بنك مختلف" in w for w in res["crossWarn"])
              and any("دفعة الايداع للشيكات الواردة فقط" in w for w in res["batchWarn"]),
              str(res))
        check("JS Arabic custody/batch import + numbered bad deposit-date error",
              res["custodyImport"]["n"] == 1
              and res["custodyImport"]["batch"] == "DEP-1"
              and res["custodyImport"]["depDate"] == "2026-12-24"
              and len(res["custodyImport"]["errors"]) == 1
              and res["custodyImport"]["errors"][0].startswith("صف "), str(res))
        check("JS backup v4 keeps batch, v3 migration blanks custody fields",
              res["restored4Batch"] == "DEP-S-01" and res["restored3Custody"] == "",
              str(res))
        check("JS status transitions legal/illegal",
              res["transitions"] == [True, False, True, False, True], str(res))
    # full-script syntax check
    full = re.search(r"<script>(.*?)</script>", html, re.S)
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as fh:
        fh.write(full.group(1))
        full_path = fh.name
    out = subprocess.run([node, "--check", full_path], capture_output=True, text=True, timeout=60)
    check("node --check full inline script", out.returncode == 0, out.stderr[:300])
else:
    NOTES.append("node not available: JS logic checked via python re-implementation only")
    print("  note node unavailable — JS execution checks skipped")

# ---------------------------------------------------------------------- CSV
with open(ROOT / "sample-data.csv", encoding="utf-8") as fh:
    rows = list(csv.DictReader(fh))
check("dates DD/MM/YYYY display + parse DMY/ISO/serial, invalid rejected",
      res["fmtD"]=="31/12/2026" and res["parseDmy"]=="2026-12-31"
      and res["parseIso"]=="2026-12-31" and res["parseSerial"]=="2026-01-01"
      and res["parseBad"]=="", str(res))
check("Excel export real DateTime dd/mm/yyyy, CSV dates DD/MM/YYYY",
      res["excelDateTime"] and res["excelNoIsoText"] and res["csvDmy"], str(res))
check("REAL round-trip exported الشيكات sheet re-import totals equal",
      res["rt"]["n"]==31 and not res["rt"]["errors"]
      and res["rt"]["before"]==res["rt"]["after"]
      and res["rt"]["outB"]==res["rt"]["outA"]==299000
      and res["rt"]["firstDue"]=="2027-01-15", str(res["rt"]))
print("ROUNDTRIP cheque n=%s totalBefore=%s totalAfter=%s netOutstanding=%s"
      % (res["rt"]["n"], res["rt"]["before"], res["rt"]["after"], res["rt"]["outA"]))

check("CSV header columns",
      list(rows[0].keys()) == ["id", "type", "cheque_no", "bank", "party", "issue_date",
                               "due_date", "amount_egp", "invoice_ref", "status",
                               "status_date", "follow_up_note", "replacement_link",
                               "clearing_account", "clearing_due", "allocation", "endorsement_chain",
                               "follow_up_date", "custody", "handover_log",
                               "deposit_batch", "deposit_date", "prepared_by",
                               "void_reason", "void_approver", "statement_date",
                               "statement_amount", "stop_date", "stop_until",
                               "stop_reason", "stop_reference", "image_ref"])
check("CSV row count = web seed", len(rows) == len(cheques))
csv_by_id = {r["id"]: r for r in rows}
check("CSV matches web seed row by row",
      all(csv_by_id[c["id"]]["cheque_no"] == c["no"]
          and float(csv_by_id[c["id"]]["amount_egp"]) == c["amount"]
          and csv_by_id[c["id"]]["status"] == c["status"]
          and csv_by_id[c["id"]]["type"] == c["type"]
          and csv_by_id[c["id"]]["due_date"] == date.fromisoformat(c["due"]).strftime("%d/%m/%Y")
          and csv_by_id[c["id"]]["follow_up_date"] == (date.fromisoformat(c["followUpDate"]).strftime("%d/%m/%Y") if c.get("followUpDate") else "")
          and csv_by_id[c["id"]]["void_approver"] == c.get("voidApprover", "")
          and csv_by_id[c["id"]]["stop_reference"] == c.get("stopReference", "")
          and csv_by_id[c["id"]]["statement_date"] == (date.fromisoformat(c["statementDate"]).strftime("%d/%m/%Y") if c.get("statementDate") else "")
          for c in cheques))
check("CSV outstanding totals match",
      sum(float(r["amount_egp"]) for r in rows
          if r["type"] == "received" and r["status"] in OUT["received"]) == EXP["recv_out"]
      and sum(float(r["amount_egp"]) for r in rows
              if r["type"] == "issued" and r["status"] in OUT["issued"]) == EXP["iss_out"])

# ------------------------------------------------------------------ workbook
from openpyxl import load_workbook

wb = load_workbook(ROOT / "cheque-register-control.xlsx")
expected_sheets = ["الرئيسية", "إعدادات", "سجل الشيكات الواردة", "سجل الشيكات الصادرة",
                   "الاستحقاقات بالأسبوع", "لوحة المتابعة", "مقاصة وتخصيص",
                   "توقعات المقاصة", "أعمار المرتجعة", "حيازة ودفعات وخطر",
                   "دفاتر وملغي وكشف وايقاف", "فحوصات", "شرح"]
check("workbook 13 sheets Home first guide last", wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("workbook Home links to every sheet + back-to-home elsewhere",
      all(any(c.hyperlink and sheet_name in str(c.hyperlink.location or "")
              for row in wb["الرئيسية"].iter_rows() for c in row)
          for sheet_name in expected_sheets[1:])
      and all(any(c.hyperlink and "الرئيسية" in str(c.hyperlink.location or "")
                  for row in wb[name].iter_rows() for c in row)
              for name in expected_sheets[1:]))
check("workbook no external links", not getattr(wb, "_external_links", []))
for name in expected_sheets:
    ws = wb[name]
    check(f"sheet RTL + print setup: {name}",
          ws.sheet_view.rightToLeft is True
          and str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4)
          and ws.page_setup.fitToWidth == 1 and bool(ws.print_area))
for name in ["سجل الشيكات الواردة", "سجل الشيكات الصادرة", "الاستحقاقات بالأسبوع",
             "لوحة المتابعة", "توقعات المقاصة", "أعمار المرتجعة", "فحوصات"]:
    check(f"freeze panes: {name}", wb[name].freeze_panes == "A4")

dash = wb["لوحة المتابعة"]
dash_formulas = [str(dash.cell(r, 2).value or "") for r in range(4, 19)]
check("dashboard KPIs are formulas (not static)",
      all(f.startswith("=") for f in dash_formulas), str(dash_formulas))
check("dashboard uses SUMIFS/COUNTIFS",
      sum("SUMIFS" in f for f in dash_formulas) >= 8
      and any("COUNTIFS" in str(dash.cell(r, 3).value or "") for r in range(4, 19)))
checks_ws = wb["فحوصات"]
check_formulas = [str(checks_ws.cell(r, 2).value or "") for r in range(4, 19)]
check("15 zero-check formulas present",
      len(check_formulas) == 15 and all(f.startswith("=") for f in check_formulas))
books_ws = wb["دفاتر وملغي وكشف وايقاف"]
check("workbook books sheet leaf formulas live",
      all(str(books_ws.cell(4, c).value or "").startswith("=") for c in range(7, 14))
      and "COUNTIFS" in str(books_ws.cell(4, 8).value)
      and str(books_ws.cell(23, 7).value).startswith("="))
cal = wb["الاستحقاقات بالأسبوع"]
check("maturity calendar formulas present",
      all(str(cal.cell(r, 2).value or "").startswith("=") for r in range(4, 11))
      and "SUMIFS" in str(cal.cell(4, 2).value))
for name, seed_n in [("سجل الشيكات الواردة", EXP["n_r"]), ("سجل الشيكات الصادرة", EXP["n_i"])]:
    ws = wb[name]
    ids = [ws.cell(r, 1).value for r in range(4, 64) if ws.cell(r, 1).value]
    check(f"{name}: seed rows", len(ids) == seed_n, str(len(ids)))
    check(f"{name}: helper formulas in seed+spare rows",
          all(str(ws.cell(r, 13).value or "").startswith("=") for r in range(4, 64))
          and all(str(ws.cell(r, 15).value or "").startswith("=") for r in range(4, 64)))
    dvs = list(ws.data_validations.dataValidation)
    check(f"{name}: v4 expected-date/age/uncovered formulas in seed+spare rows",
          all(str(ws.cell(r, 18).value or "").startswith("=") for r in range(4, 64))
          and all(str(ws.cell(r, 19).value or "").startswith("=") for r in range(4, 64))
          and all(str(ws.cell(r, 21).value or "").startswith("=") for r in range(4, 64)))
    check(f"{name}: status/bank/amount validations", len(dvs) >= 3,
          str([(dv.type, dv.formula1) for dv in dvs]))
    yellow = str(ws.cell(4, 1).fill.fgColor.rgb or "")
    blue = str(ws.cell(4, 13).fill.fgColor.rgb or "")
    check(f"{name}: yellow inputs / blue formulas",
          yellow.endswith("FFF2CC") and blue.endswith("DDEBF7"), f"{yellow} {blue}")
settings = wb["إعدادات"]
check("settings as-of + thresholds",
      str(settings["B4"].value)[:10] == "2026-12-26"
      and settings["B5"].value == 30 and settings["B6"].value == 7
      and settings["B7"].value == 30 and settings["B8"].value == 0)
fc_ws = wb["توقعات المقاصة"]
check("workbook forecast weekly formulas + min/warning formulas",
      all(str(fc_ws.cell(r, 4).value or "").startswith("=") for r in range(4, 17))
      and "SUMIFS" in str(fc_ws.cell(4, 4).value)
      and str(fc_ws["D20"].value).startswith("=MIN(")
      and "INDEX" in str(fc_ws["D21"].value))
ag_ws = wb["أعمار المرتجعة"]
check("workbook aging bucket formulas live from registers",
      all(str(ag_ws.cell(r, 3).value or "").startswith("=") for r in range(4, 8))
      and "SUMIFS" in str(ag_ws.cell(4, 3).value)
      and "COUNTIFS" in str(ag_ws.cell(4, 2).value))
check("builder has no macros/external-link code",
      "vba" not in builder.lower() and "http" not in builder.split("المؤلف")[0][-2000:])

# LibreOffice recalc: zero-check cells must evaluate to 0, KPIs to seed totals
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as tmp:
        proc = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", tmp, str(ROOT / "cheque-register-control.xlsx")],
            capture_output=True, text=True, timeout=180)
        converted = Path(tmp) / "cheque-register-control.xlsx"
        check("LibreOffice recalc conversion", proc.returncode == 0 and converted.is_file(),
              proc.stderr[:300])
        if converted.is_file():
            rwb = load_workbook(converted, data_only=True)
            rdash = rwb["لوحة المتابعة"]
            got = [rdash.cell(r, 2).value for r in range(4, 19)]
            exp_dash = [EXP["recv_out"], EXP["iss_out"], EXP["net"], EXP["due_week"],
                        EXP["overdue_not_dep"], EXP["stale"], EXP["bounced_r"],
                        EXP["bounced_i"], EXP["bounced"], EXP["iss_due30"],
                        EXP["cleared_r"], EXP["endorsed"], EXP["cleared_i"],
                        EXP["total_r"], EXP["total_i"]]
            check("LibreOffice dashboard values = seed totals",
                  all(g is not None and abs(g - e) < 0.01 for g, e in zip(got, exp_dash)),
                  str(got))
            rchecks = rwb["فحوصات"]
            diffs = [rchecks.cell(r, 2).value for r in range(4, 19)]
            check("LibreOffice zero-check cells all = 0",
                  all(v is not None and abs(v) < 0.005 for v in diffs), str(diffs))
            rcal = rwb["الاستحقاقات بالأسبوع"]
            rv3 = rwb["مقاصة وتخصيص"]
            check("LibreOffice v3 clearing checks zero + allocation totals",
                  abs(rv3["D18"].value or 0) < 0.005 and abs(rv3["D19"].value or 0) < 0.005
                  and abs(rv3["E20"].value - 232300) < 0.01 and abs(rv3["F20"].value - 16000) < 0.01,
                  str([rv3["D18"].value, rv3["D19"].value, rv3["E20"].value, rv3["F20"].value]))
            rfc = rwb["توقعات المقاصة"]
            check("LibreOffice forecast 90d totals = outstanding, min weekly projected",
                  abs(rfc["D17"].value - EXP["recv_out"]) < 0.01
                  and abs(rfc["E17"].value - EXP["iss_out"]) < 0.01
                  and abs(rfc["H17"].value - EXP["net"]) < 0.01
                  and abs(rfc["D20"].value - 136000) < 0.01
                  and str(rfc["D21"].value)[:10] == "2027-01-01",
                  str([rfc["D17"].value, rfc["E17"].value, rfc["H17"].value,
                       rfc["D20"].value, rfc["D21"].value]))
            rag = rwb["أعمار المرتجعة"]
            check("LibreOffice aging buckets + zero checks",
                  [rag.cell(r, 2).value for r in range(4, 8)] == [1, 1, 1, 1]
                  and [rag.cell(r, 3).value for r in range(4, 8)] == [14200, 47000, 18600, 33000]
                  and abs(rag["D8"].value - 65800) < 0.01
                  and abs(rag["C16"].value or 0) < 0.005
                  and abs(rag["C17"].value or 0) < 0.005,
                  str([[rag.cell(r, c).value for c in range(2, 5)] for r in range(4, 9)]))
            rcust = rwb["حيازة ودفعات وخطر"]
            check("LibreOffice custody/batch/risk values + batch zero diff",
                  abs(rcust["B4"].value - EXP["recv_out"]) < 0.01
                  and abs(rcust["B5"].value - 36500) < 0.01
                  and abs(rcust["B6"].value - 254400) < 0.01
                  and abs(rcust["B7"].value - 44400) < 0.01
                  and abs(rcust["B8"].value - 210000) < 0.01
                  and abs(rcust["B9"].value or 0) < 0.005
                  and abs(rcust["B12"].value - 28000) < 0.01
                  and abs(rcust["B13"].value - 16400) < 0.01,
                  str([rcust.cell(r, 2).value for r in range(4, 14)]))
            rbooks = rwb["دفاتر وملغي وكشف وايقاف"]
            check("LibreOffice v5 book leaves + void/statement/stop summary",
                  [rbooks.cell(4, c).value for c in range(7, 14)]
                  == [25, 11, 1, 13, 500113, 0, 0]
                  and [rbooks.cell(r, 7).value for r in range(11, 26)]
                  == [25, 11, 1, 13, 0, 0, 2, 2, 7, 5, 1, 1, 0, 1, 0]
                  and abs(rbooks.cell(17, 8).value - 36800) < 0.01
                  and abs(rbooks.cell(19, 8).value - 385000) < 0.01
                  and abs(rbooks.cell(21, 8).value + 50) < 0.01
                  and abs(rbooks.cell(24, 8).value - 21300) < 0.01,
                  str([rbooks.cell(4, c).value for c in range(7, 14)]))
            check("LibreOffice maturity totals reconcile",
                  abs((rcal["B10"].value or -1) - EXP["recv_out"]) < 0.01
                  and abs((rcal["D10"].value or -1) - EXP["iss_out"]) < 0.01
                  and abs(rcal["B12"].value or 0) < 0.005
                  and abs(rcal["B13"].value or 0) < 0.005)
else:
    NOTES.append("LibreOffice not available: workbook recalc skipped")
    print("  note LibreOffice unavailable — recalc checks skipped")

# ------------------------------------------------------- preview/README/scope
check("preview labelled illustration, not screenshot",
      "SAMPLE illustration — not a screenshot" in preview)
for token in ["507,250", "208,250", "112,800", "299,000", "120,050", "64,500"]:
    check(f"preview shows {token}", token in preview)
for token in ["507,250", "208,250", "299,000", "120,050", "36,500", "112,800",
              "456,050", "65,800", "157,150", "الإصدار 4 — 29/12/2026",
              "الإصدار 5 — 02/01/2027", "500113", "36,800", "243,500",
              "الحساب الوسيط للمقاصة", "سلسلة التظهير",
              "توقعات المقاصة", "أعمار المرتجعة", "ليست ضمانا من البنك", "cheque-register-control",
              "https://ahmedezzat72.github.io/", "https://github.com/ahmedezzat72",
              "أحمد عزت أحمد", "python3 tests/run_tests.py", "build_workbook.py"]:
    check(f"README contains {token}", token in readme)
check("README live URL present (published v2)",
      "https://ahmedezzat72.github.io/cheque-register-control/" in readme)

# ---------------------------------------------------------- forbidden claims
# word-boundary patterns so "Post-Dated"/"position" and «المرتبطة» are not
# false positives for POS / مرتب
forbidden = [r"\bPOS\b", r"\bOdoo\b", r"\bSAP\b", r"\bQuickBooks\b",
             r"\bXero\b", r"Power ?BI", r"\bIFRS\b", r"\bsalary\b",
             r"(?<![\u0600-\u06FF])راتب(?![\u0600-\u06FF])",
             r"(?<![\u0600-\u06FF])مرتب(?![\u0600-\u06FF])",
             r"\bShebin\b", "شبين", r"tax expert", "خبير ضرائب",
             r"full month-end", "إقفال شهري كامل"]
blob = html + readme + preview
hits = [w for w in forbidden if re.search(w, blob, re.I)]
check("no forbidden claims (tools/salary/location/tax/close)", not hits, str(hits))

v4_phrases = ["توقعات حركة البنك من المقاصة", "أعمار متابعة الشيكات المرتجعة",
              "رصيد بنكي افتتاحي (يدخله المستخدم، اختياري)",
              "موعد المتابعة القادم (اختياري)",
              "توقعات مبنية على التواريخ المتوقعة وليست ضمانا من البنك",
              "أدنى رصيد متوقع", "متابعة متأخرة عن موعدها",
              "أكثر من 60 يوما", "مغطى ببديل", "غير مغطى ببديل",
              "الحيازة ودفعات الايداع وخطر الطرف", "مكان الحفظ / الحيازة الحالية",
              "سجل التسليم", "رقم دفعة الايداع (وارد فقط)",
              "فحص دفعات الايداع (الفرق لازم صفر)", "نسبة الارتجاع من المحسوم",
              "رقم الشيك نفسه موجود على بنك مختلف", "الوضع الداكن"]
check("v4 added Arabic phrases present with no shadda",
      all(ph in html + readme and "\u0651" not in ph for ph in v4_phrases))
v5_phrases = ["دفاتر الشيكات والملغي وكشف البنك وايقاف الصرف", "الورقة التالية",
              "فجوات غير مفسرة", "معتمد الالغاء (مختلف عن المعد)",
              "مطابقة سطر كشف البنك", "غير مطابق بعد",
              "تعليمة ايقاف صرف", "مرجع صورة الشيك (نص فقط، بلا رفع)",
              "الورقة الملغاة مستهلكة"]
check("v5 added Arabic phrases present with no shadda",
      all(ph in html + readme and "\u0651" not in ph for ph in v5_phrases))
check("no salary/price/hours/location exclusions in v4 surfaces",
      not re.search(r"Shebin|شبين|\bsalary\b|EGP/month|per month|/week\b",
                    html + readme, re.I))

print()
for note in NOTES:
    print(f"NOTE: {note}")
print(f"{CHECKS - len(FAILURES)}/{CHECKS} checks passed")
if FAILURES:
    print("FAILED:", ", ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")
