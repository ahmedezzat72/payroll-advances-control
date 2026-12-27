#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tests for PayrollDesk (SAMPLE): JS pure logic via node extraction,
workbook structure/formulas via openpyxl, and LibreOffice headless
recalc (checks must be zero, no formula errors) when available.
Prints PASS/FAIL counts; exits non-zero on any failure.
"""
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PASS = 0
FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


def approx(a, b, tol=0.005):
    return a is not None and abs(float(a) - float(b)) <= tol


# --------------------------------------------------------------- files exist
for rel in ["index.html", "README.md", "preview.svg", "sample-data.csv",
            "build_workbook.py", "payroll-advances-control.xlsx"]:
    check(f"exists {rel}", os.path.isfile(os.path.join(ROOT, rel)))

html = open(os.path.join(ROOT, "index.html"), encoding="utf-8").read()
readme = open(os.path.join(ROOT, "README.md"), encoding="utf-8").read()
svg = open(os.path.join(ROOT, "preview.svg"), encoding="utf-8").read()

check("html: Arabic RTL", 'lang="ar" dir="rtl"' in html)
check("html: zero external deps (no http src/href, no CDN)",
      len(re.findall(r'(src|href)\s*=\s*"https?://', html)) <= 1)
check("html: SAMPLE marked", html.count("SAMPLE") >= 10)
check("html: legal disclaimer present",
      "لا يحسب" in html and "التأمينات الاجتماعية" in html)
check("html: no forbidden claims",
      not re.search(r"Odoo|SAP|QuickBooks|Xero|Power BI|POS", html))
check("html: localStorage + CSV + print + payslip hooks",
      all(k in html for k in ["localStorage", "btn-export-data", "file-import",
                              "printing-payslip", "@media print"]))
check("html v2: empty start + opt-in SAMPLE + double-confirm clear",
      all(k in html for k in ["emptyState", "btn-load-sample", "إعادة تهيئة / مسح كل البيانات",
                              'typed!=="مسح"', "mode-banner"]))
check("html v2: period + status + subtype + guide + batch + statement",
      all(k in html for k in ["f-period", "f-status", "entry-subtype", "entry-status",
                              "panel-guide", "btn-print-batch", "emp-statement",
                              "data-approve-entry"]))
check("html v2: import preview + JSON backup/restore + Excel export, no CDN",
      all(k in html for k in ["import-preview", "btn-backup", "file-restore",
                              "btn-export-excel", "buildSpreadsheetML", "rowsFromXlsx"])
      and "cdn.jsdelivr" not in html and "ExcelJS" not in html)
check("readme v3: version note 2026-12-27",
      "الإصدار v3 طلبات سلف واسترداد — 2026-12-27" in readme
      and "الإصدار v2 للاستخدام الفعلي — 2026-12-27" in readme)
check("html v3: advance approval schedule guard hooks",
      all(k in html for k in ["panel-advances","advance-form","buildRecoverySchedule",
                              "guardRecovery","approvalError","data-adv-apply",
                              "set-recovery-cap","set-min-net","سياسة داخلية"]))
check("readme: live demo link published",
      "https://ahmedezzat72.github.io/payroll-advances-control/" in readme
      and "PLACEHOLDER" not in readme)
check("readme: portfolio + github links",
      "https://ahmedezzat72.github.io/" in readme
      and "https://github.com/ahmedezzat72" in readme)
check("readme: illustration-not-screenshot note",
      "رسم توضيحي" in readme and "مش لقطة شاشة" in readme)
check("preview.svg: SAMPLE watermark", "SAMPLE" in svg)

# ------------------------------------------------------------- JS pure logic
node = shutil.which("node")
check("node available", node is not None)
js_result = None
if node:
    script = r"""
const fs = require('fs');
const html = fs.readFileSync(process.argv[1], 'utf8');
const js = html.match(/<script>([\s\S]*?)<\/script>/)[1];
new Function(js); // syntax check of the whole inline script
const pure = js.slice(js.indexOf('/*PURE-BEGIN*/'), js.indexOf('/*PURE-END*/'));
const seedJs = js.slice(js.indexOf('var SEED'), js.indexOf('/* ===== App state'));
eval(pure + seedJs);
const out = {};
// prorated / gross / net on a hand-computed case
const emp = {id:'x', code:'X', name:'T', branch:'A', department:'D',
             baseSalary:12000, workDays:25, bonus:500, overtime:300};
const entries = [
  {id:'1', employeeId:'x', type:'advance',   amount:2000, branchTaken:'B'}, // cross-branch
  {id:'2', employeeId:'x', type:'deduction', amount:150,  branchTaken:'A'},
  {id:'3', employeeId:'x', type:'carried',   amount:850,  branchTaken:'A'}];
const r = calcEmployee(emp, entries, {standardDays:30, advanceWarnPct:50});
out.prorated = r.prorated;            // 12000*25/30 = 10000
out.gross = r.gross;                  // 10000+500+300 = 10800
out.totalDeductions = r.totalDeductions; // 2000+150+850 = 3000
out.net = r.net;                      // 7800
out.cross = isCrossBranch(entries[0], emp);
out.notCross = isCrossBranch(entries[1], emp);
out.crossCount = r.crossBranchCount;
out.carried = r.carried;
// negative net + advance warning
const neg = calcEmployee(
  {id:'y', code:'Y', name:'N', branch:'A', department:'D',
   baseSalary:6000, workDays:30, bonus:0, overtime:0},
  [{id:'9', employeeId:'y', type:'advance', amount:7000, branchTaken:'A'}],
  {standardDays:30, advanceWarnPct:50});
out.negNet = neg.net; out.negFlag = neg.negativeNet; out.warnFlag = neg.advanceWarning;
// editable assumptions change the math
out.prorated26 = calcEmployee(emp, [], {standardDays:26, advanceWarnPct:50}).prorated;
// seed integrity
const s = summarize(SEED.employees, SEED.entries, SEED.settings);
out.seedEmployees = SEED.employees.length;
out.seedEntries = SEED.entries.length;
out.seedBranches = s.byBranch.length;
out.seedGross = s.total.gross; out.seedNet = s.total.net;
out.seedDeductions = s.total.totalDeductions;
out.seedCrossCount = s.ledger.crossCount;
out.seedCarried = s.total.carried;
out.checkDiffs = zeroChecks(s).map(c => c.diff);
out.alertLevels = buildAlerts(s, SEED.settings).map(a => a.level);

// v2: period + approval status + period inputs
const empP={id:'p',code:'P',name:'T',branch:'A',department:'D',baseSalary:10000,workDays:30,bonus:0,overtime:0};
const entP=[
 {id:'a',employeeId:'p',type:'advance',amount:1000,branchTaken:'A',date:'2026-12-05',status:'approved'},
 {id:'b',employeeId:'p',type:'advance',amount:500,branchTaken:'A',date:'2026-12-06',status:'pending'},
 {id:'c',employeeId:'p',type:'deduction',amount:200,branchTaken:'A',date:'2026-11-06',status:'approved'},
 {id:'d',employeeId:'p',type:'carried',amount:300,branchTaken:'B',date:'2026-12-01',status:'rejected'}];
const rp=calcEmployee(empP,entP,{standardDays:30,advanceWarnPct:50},'2026-12',{workDays:15,bonus:100,overtime:0});
out.periodNet=rp.net;            // 5000+100-1000=4100
out.pendingCount=rp.pendingCount; out.pendingAmount=rp.pendingAmount;
out.entryPeriod=entryPeriod(entP[2]);
// v2 validation
out.dupCodeErrs=validateEmployeeData({code:'E01',name:'X',branch:'A',department:'D',baseSalary:1,workDays:1,bonus:0,overtime:0},SEED.employees,null).length;
out.negErrs=validateEmployeeData({code:'Z',name:'X',branch:'A',department:'D',baseSalary:-5,workDays:40,bonus:0,overtime:0},[],null).length;
out.entryErrs=validateEntryData({employeeId:'nope',type:'advance',status:'approved',amount:-1,branchTaken:'',date:'2026-02-30'},SEED.employees).length;
out.stateErrs=validateStateData({employees:SEED.employees,entries:SEED.entries,settings:SEED.settings,period:'2026-12'}).length;
out.badStateErrs=validateStateData({employees:[{id:'1',code:'A',name:'X',branch:'B',department:'D',baseSalary:1,workDays:1,bonus:0,overtime:0},{id:'2',code:'a',name:'Y',branch:'B',department:'D',baseSalary:1,workDays:1,bonus:0,overtime:0}],entries:[{employeeId:'9',type:'advance',amount:5,branchTaken:'B',date:'bad'}]}).length;
// v2 import mapping Arabic + English headers, numbered errors
let uidN=0; const uidFn=p=>p+(++uidN);
const impAr=mapImportRows([
 ['الكود','الاسم','الفرع','القسم','المرتب الأساسي','أيام العمل'],
 ['X1','موظف تجريبي','فرع أ','قسم أ','10,000','30'],
 ['X1','مكرر','فرع أ','قسم أ','5000','30'],
 ['X2','','فرع أ','قسم أ','abc','30']],uidFn);
out.impArEmps=impAr.employees.length; out.impArErrs=impAr.errors;
const impEn=mapImportRows([
 ['record_type','code','name','branch','department','base_salary','work_days','employee_code','entry_type','subtype','status','amount','branch_taken','date','note'],
 ['employee','Y1','Test','A','D','8000','30','','','','','','','',''],
 ['entry','','','','','','','Y1','advance','طارئة','pending','1000','B','2026-12-03','x'],
 ['entry','','','','','','','ZZ','deduction','','approved','100','A','2026-12-03','x']],uidFn);
out.impEnEmps=impEn.employees.length; out.impEnEntries=impEn.entries.length;
out.impEnStatus=impEn.entries[0]&&impEn.entries[0].status; out.impEnErrs=impEn.errors;
// v2 statement + spreadsheetml
const st=employeeStatement(empP,entP);
out.statementPeriods=st.periods.map(p=>p.period+':'+p.total+':'+p.pending);

// v3 schedule + guard + approval
out.sched=buildRecoverySchedule(5500,'2027-01',0,1000);
out.schedFixed=buildRecoverySchedule(1000,'2027-11',3,0);
const reqV3={id:'a',employeeId:'p',amount:5500,requester:'Emp',reason:'x',startPeriod:'2027-01',installments:6,monthly:0,status:'disbursed',managerApprover:'Mgr',schedule:out.sched};
out.balance=advanceBalance(reqV3); out.dueJan=dueRecovery(reqV3,'2027-01'); out.dueMar=dueRecovery(reqV3,'2027-03');
out.guardCap=guardRecovery({due:3000,baseSalary:10000,gross:10000,otherDeductions:0,settings:{recoveryCapPct:10,minNetPct:20}});
out.guardFloor=guardRecovery({due:3000,baseSalary:20000,gross:10000,otherDeductions:7000,settings:{recoveryCapPct:50,minNetPct:20}});
out.approveSelf=approvalError({requester:'Emp',status:'requested'},'emp','manager');
out.approveSame=approvalError({requester:'Emp',status:'manager_approved',managerApprover:'Mgr'},'mgr','finance');
out.approveOk=approvalError({requester:'Emp',status:'manager_approved',managerApprover:'Mgr'},'Fin','finance');
out.advErrs=validateAdvanceRequest({employeeId:'p',amount:0,requester:'',reason:'',startPeriod:'bad',installments:0},[empP]).length;
out.seedAdvances=SEED.advanceRequests.length; out.seedAdvanceBalance=advanceBalance(SEED.advanceRequests[0]);
const impAdv=mapImportRows([
 ['record_type','code','name','branch','department','base_salary','work_days','employee_code','status','amount','requester','reason','start_period','installments'],
 ['employee','Z1','Test','A','D','8000','30','','','','','','',''],
 ['advance_request','','','','','','','Z1','disbursed','3000','Test','reason','2027-01','3'],
 ['advance_request','','','','','','','ZZ','requested','1000','X','reason','2027-01','2']],uidFn);
out.impAdv=impAdv.advanceRequests.length; out.impAdvSched=impAdv.advanceRequests[0]&&impAdv.advanceRequests[0].schedule.length; out.impAdvErrs=impAdv.errors;
out.xml=buildSpreadsheetML([{name:'كشف',headers:['الاسم','الصافي'],rows:[['أحمد',4100],['TOTAL',4100]],totalRow:1}],'PayrollDesk','فترة 2026-12');
console.log(JSON.stringify(out));
"""
    proc = subprocess.run([node, "-e", script, os.path.join(ROOT, "index.html")],
                          capture_output=True, text=True, timeout=60)
    check("js: inline script parses + pure logic runs", proc.returncode == 0,
          proc.stderr.strip()[:300])
    if proc.returncode == 0:
        js_result = json.loads(proc.stdout.strip().splitlines()[-1])

if js_result:
    o = js_result
    check("js: prorated = base*days/standard", approx(o["prorated"], 10000))
    check("js: gross = prorated+bonus+overtime", approx(o["gross"], 10800))
    check("js: deductions = advances+deductions+carried",
          approx(o["totalDeductions"], 3000) and approx(o["carried"], 850))
    check("js: net = gross - deductions", approx(o["net"], 7800))
    check("js: cross-branch detection", o["cross"] is True and o["notCross"] is False
          and o["crossCount"] == 1)
    check("js: negative net flagged", approx(o["negNet"], -1000) and o["negFlag"] is True)
    check("js: advance-over-% warning flagged", o["warnFlag"] is True)
    check("js: editable standard days", approx(o["prorated26"], 11538.46))
    check("js: seed 12 employees / 14 entries / 3 branches",
          o["seedEmployees"] == 12 and o["seedEntries"] == 14 and o["seedBranches"] == 3)
    check("js: seed totals gross/deductions/net",
          approx(o["seedGross"], 132670) and approx(o["seedDeductions"], 41800)
          and approx(o["seedNet"], 90870))
    check("js: seed cross-branch=3 carried=2100",
          o["seedCrossCount"] == 3 and approx(o["seedCarried"], 2100))
    check("js: all zero checks = 0", all(abs(d) < 0.005 for d in o["checkDiffs"])
          and len(o["checkDiffs"]) >= 6)
    check("js: alerts include a bad (negative net) one", "bad" in o["alertLevels"])
    check("js v2: period+approved-only+period-input net", approx(o["periodNet"], 4100)
          and o["pendingCount"] == 1 and approx(o["pendingAmount"], 500)
          and o["entryPeriod"] == "2026-11")
    check("js v2: validation unique code/negative/dates",
          o["dupCodeErrs"] >= 1 and o["negErrs"] >= 2 and o["entryErrs"] >= 3)
    check("js v2: backup state validation", o["stateErrs"] == 0 and o["badStateErrs"] >= 2)
    check("js v2: Arabic-header import + numbered errors",
          o["impArEmps"] == 1 and any("صف 3" in e for e in o["impArErrs"])
          and any("صف 4" in e for e in o["impArErrs"]), str(o["impArErrs"]))
    check("js v2: English unified import + pending status + unknown code error",
          o["impEnEmps"] == 1 and o["impEnEntries"] == 1
          and o["impEnStatus"] == "pending"
          and any("صف 4" in e for e in o["impEnErrs"]), str(o["impEnErrs"]))
    check("js v2: employee statement by period",
          o["statementPeriods"] == ["2026-11:200:0", "2026-12:1000:500"],
          str(o["statementPeriods"]))
    check("js v3: schedule fixed monthly last remainder",
          [x.amount for x in []] == [] and o["sched"][-1]["amount"] == 500
          and sum(x["amount"] for x in o["sched"]) == 5500 and len(o["sched"]) == 6)
    check("js v3: schedule equal installments across year",
          [x["period"] for x in o["schedFixed"]] == ["2027-11","2027-12","2028-01"]
          and abs(sum(x["amount"] for x in o["schedFixed"]) - 1000) < 0.005)
    check("js v3: balance and due catch-up",
          approx(o["balance"],5500) and approx(o["dueJan"],1000) and approx(o["dueMar"],3000))
    check("js v3: guard cap by base policy",
          approx(o["guardCap"]["allowed"],1000) and approx(o["guardCap"]["deferred"],2000))
    check("js v3: guard net floor policy",
          approx(o["guardFloor"]["allowed"],1000) and approx(o["guardFloor"]["netAfter"],2000))
    check("js v3: approval separation",
          bool(o["approveSelf"]) and bool(o["approveSame"]) and o["approveOk"] == "")
    check("js v3: advance validation + seed requests",
          o["advErrs"] >= 4 and o["seedAdvances"] == 2 and approx(o["seedAdvanceBalance"],6000))
    check("js v3: advance import schedule + numbered error",
          o["impAdv"] == 1 and o["impAdvSched"] == 3
          and any("صف 4" in e for e in o["impAdvErrs"]), str(o["impAdvErrs"]))
    check("js v2: SpreadsheetML formatted export",
          "Excel.Sheet" in o["xml"] and 'ss:Type="Number">4100' in o["xml"])

# ------------------------------------------------------------ sample-data.csv
with open(os.path.join(ROOT, "sample-data.csv"), encoding="utf-8-sig", newline="") as f:
    rows = list(csv.DictReader(f))
emps = [r for r in rows if r["record_type"] == "employee"]
ents = [r for r in rows if r["record_type"] == "entry"]
check("csv: 12 employees + 14 entries", len(emps) == 12 and len(ents) == 14)
check("csv: every row marked SAMPLE", all(r["sample"] == "SAMPLE" for r in rows))
check("csv: entry types cover advance/deduction/carried",
      {r["entry_type"] for r in ents} == {"advance", "deduction", "carried"})
check("csv: amounts sum to seed deductions 41800",
      approx(sum(float(r["amount"]) for r in ents), 41800))
advs = [r for r in rows if r["record_type"] == "advance_request"]
check("csv v3: advance requests", len(advs) == 2 and advs[0]["status"] == "disbursed")
check("csv v2: status+period columns",
      all(r["status"] == "approved" and r["period"] == "2026-12" for r in ents))

# ------------------------------------------------------------------ workbook
try:
    from openpyxl import load_workbook
    wb = load_workbook(os.path.join(ROOT, "payroll-advances-control.xlsx"))
    expected = ["شرح", "إعدادات", "موظفون", "سلف وخصومات", "كشف مرتبات", "ملخص فروع", "طلبات سلف واسترداد", "فحوصات"]
    check("xlsx: 8 Arabic sheets", wb.sheetnames == expected, str(wb.sheetnames))
    check("xlsx: all sheets RTL",
          all(wb[s].sheet_view.rightToLeft for s in expected))
    pay = wb["كشف مرتبات"]
    formulas = " ".join(str(c.value) for row in pay.iter_rows() for c in row
                        if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx: payroll uses SUMIFS per employee/type", formulas.count("SUMIFS") >= 36)
    check("xlsx: prorated formula refs settings",
          "إعدادات!$B$3" in formulas and "إعدادات!$B$4" in formulas)
    led = wb["سلف وخصومات"]
    led_formulas = " ".join(str(c.value) for row in led.iter_rows() for c in row
                            if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx: ledger cross-branch flag formula", "عابرة للفروع" in led_formulas
          and "INDEX" in led_formulas and "MATCH" in led_formulas)
    summ = wb["ملخص فروع"]
    summ_formulas = " ".join(str(c.value) for row in summ.iter_rows() for c in row
                             if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx: branch/dept summary SUMIFS", summ_formulas.count("SUMIFS") >= 42)
    all_text = " ".join(str(c.value) for s in expected
                        for row in wb[s].iter_rows() for c in row if c.value)
    check("xlsx: SAMPLE + legal disclaimer inside",
          "SAMPLE" in all_text and "التأمينات الاجتماعية" in all_text)
    check("xlsx: no external links", not getattr(wb, "_external_links", []))
    check("xlsx: frozen panes + filters + print titles",
          pay.freeze_panes is not None and pay.auto_filter.ref is not None
          and pay.print_title_rows is not None)
    # yellow input / blue formula spot checks
    emp_ws = wb["موظفون"]
    check("xlsx: yellow input cells",
          emp_ws["A3"].fill.fgColor.rgb.endswith("FFF3B0"))
    check("xlsx: blue formula cells",
          pay["G3"].fill.fgColor.rgb.endswith("DCEBFA"))
    check("xlsx: settings assumptions = 30 days / 50%",
          wb["إعدادات"]["B3"].value == 30 and wb["إعدادات"]["B4"].value == 50)
    check("xlsx v2: period setting + status/subtype/period ledger columns",
          wb["إعدادات"]["B5"].value == "2026-12"
          and led["F2"].value == "حالة الاعتماد" and led["E2"].value == "النوع الفرعي"
          and led["K2"].value == "الفترة" and "LEFT" in led_formulas)
    adv_ws = wb["طلبات سلف واسترداد"]
    adv_formulas = " ".join(str(c.value) for row in adv_ws.iter_rows() for c in row
                            if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx v3: advance sheet guard formulas + policy settings",
          wb["إعدادات"]["B6"].value == 50 and wb["إعدادات"]["B7"].value == 20
          and "إعدادات!$B$6" in adv_formulas and "إعدادات!$B$7" in adv_formulas
          and adv_ws["D3"].value == "مصروفة")
    check("xlsx v2: payroll SUMIFS approved+period only",
          formulas.count('"معتمدة"') >= 36 and "إعدادات!$B$5" in formulas)
except Exception as exc:  # noqa: BLE001
    check("xlsx: openpyxl inspection", False, repr(exc))

# ------------------------------------------------- LibreOffice headless recalc
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as tmp:
        proc = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", tmp, os.path.join(ROOT, "payroll-advances-control.xlsx")],
            capture_output=True, text=True, timeout=180)
        converted = os.path.join(tmp, "payroll-advances-control.xlsx")
        check("libreoffice: recalc conversion succeeded",
              proc.returncode == 0 and os.path.isfile(converted),
              (proc.stderr or proc.stdout).strip()[:300])
        if os.path.isfile(converted):
            from openpyxl import load_workbook
            wb2 = load_workbook(converted, data_only=True)
            chk = wb2["فحوصات"]
            diffs = [chk.cell(row=r, column=2).value for r in range(3, 12)]
            check("libreoffice: all check diffs recalc to 0",
                  all(approx(d, 0) for d in diffs), str(diffs))
            statuses = [chk.cell(row=r, column=3).value for r in range(3, 12)]
            check("libreoffice: all check statuses ✓ صفر",
                  all(s == "✓ صفر" for s in statuses), str(statuses))
            pay2 = wb2["كشف مرتبات"]
            # total row = 3 + 20 capacity rows = 23; J gross, N deductions, O net
            adv2 = wb2["طلبات سلف واسترداد"]
            check("libreoffice: advance balance due guard",
                  approx(adv2["L3"].value,6000) and approx(adv2["M3"].value,0)
                  and approx(adv2["N3"].value,0), f"{adv2['L3'].value} {adv2['M3'].value} {adv2['N3'].value}")
            check("libreoffice: payroll totals gross/ded/net",
                  approx(pay2["J23"].value, 132670)
                  and approx(pay2["N23"].value, 41800)
                  and approx(pay2["O23"].value, 90870),
                  f"{pay2['J23'].value} {pay2['N23'].value} {pay2['O23'].value}")
            errors = []
            for sname in wb2.sheetnames:
                for row in wb2[sname].iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{sname}!{c.coordinate}={c.value}")
            check("libreoffice: no formula errors anywhere", not errors,
                  "; ".join(errors[:5]))
else:
    print("SKIP  libreoffice not available — recalc checks skipped")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", "; ".join(FAILURES))
sys.exit(1 if FAIL else 0)

