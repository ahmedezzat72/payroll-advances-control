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
check("readme v3: version note 27/12/2026",
      "الإصدار v3 طلبات سلف واسترداد — 27/12/2026" in readme
      and "الإصدار v2 للاستخدام الفعلي — 27/12/2026" in readme)
check("readme v4: version note 28/12/2026 + lock/variance/bank",
      "الإصدار v4 اعتماد فترة ومقارنة وتحويل بنكي — 28/12/2026" in readme
      and "سجل تدقيق" in readme and "الاستثناءات" in readme)
check("html v4: period lock + variance + bank hooks",
      all(k in html for k in ["panel-period", "data-period-action", "transitionPeriod",
                              "varianceReport", "bankTransfer", "buildBankTransferCSV",
                              "emp-bank-name", "emp-bank-account", "btn-export-bank",
                              "audit-log", "variance-threshold", "مقارنة الفترات",
                              "تحويل بنكي", "migrateLegacyState"]))
check("readme v5: version note 29/12/2026 + control center",
      "الإصدار v5 مركز متابعة السلف — 29/12/2026" in readme
      and "توقع الاسترداد لست فترات" in readme and "version 5" in readme)
check("html v5: advance control center hooks",
      all(k in html for k in ["panel-advance-control", "tab-advance-control",
                              "advanceControlCenter", "advanceAgingBuckets",
                              "overdueInstallments", "recoveryForecast",
                              "employeeAdvanceBalances", "set-balance-alert",
                              "advance-aging-table", "advance-overdue-table",
                              "advance-forecast-table", "advance-employee-table",
                              "مركز متابعة السلف"]))
check("readme v6: version note 02/01/2027 + pre-release + JSON v6",
      "الإصدار v6 رقابة قبل الصرف — 02/01/2027" in readme
      and "قبول موثق" in readme and "version 6" in readme
      and "الحساب الفارغ لا يعد مكررا" in readme)
check("html v6: pre-release card + clearance form + backup v6",
      all(k in html for k in ["pre-release-card", "pre-release-kpis",
                              "pre-release-table", "pre-release-movers-table",
                              "pre-release-clearance-form", "control-clearance-key",
                              "control-clearance-by", "control-clearance-note",
                              "preReleaseControl", "normalizeBankAccount",
                              "duplicateBankAccounts", "controlClearances",
                              "رقابة قبل الصرف", "جاهز للاعتماد", "version:6"])
      and "PayrollDesk v6" in html)
check("arabic text has no shadda in html/readme",
      "\u0651" not in html and "\u0651" not in readme)
check("html v4: lock guards at edit points",
      html.count("lockedAlert(") >= 6 and "periodEditError(state.periodMeta" in html)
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
// v4 period approval + lock + audit
let meta={};
out.tPrepare=transitionPeriod(meta,'2026-12','prepare','Ahmed','', '2026-12-28T10:00:00Z');
out.tReviewEarly=transitionPeriod(meta,'2026-12','approve','Boss','', '2026-12-28T10:01:00Z');
out.tReview=transitionPeriod(meta,'2026-12','review','Reviewer','', '2026-12-28T10:02:00Z');
out.tApproveSelf=transitionPeriod(meta,'2026-12','approve','ahmed','', '2026-12-28T10:03:00Z');
out.tApprove=transitionPeriod(meta,'2026-12','approve','Boss','', '2026-12-28T10:04:00Z');
out.bankBeforeLock=bankTransfer(SEED.employees,SEED.entries,SEED.settings,'2026-12',{},meta);
out.tLock=transitionPeriod(meta,'2026-12','lock','Boss','', '2026-12-28T10:05:00Z');
out.locked=isPeriodLocked(meta,'2026-12');
out.lockEditError=periodEditError(meta,'2026-12');
out.canEditLocked=canEditPeriod(meta,'2026-12');
out.tUnlockNoReason=transitionPeriod(meta,'2026-12','unlock','Boss','', '2026-12-28T10:06:00Z');
out.tUnlock=transitionPeriod(meta,'2026-12','unlock','Boss','تصحيح مكافأة', '2026-12-28T10:07:00Z');
out.afterUnlock=periodStatus(meta,'2026-12');
out.auditTrail=[out.tPrepare.audit,out.tReview.audit,out.tApprove.audit,out.tLock.audit,out.tUnlock.audit]
  .map(a=>a.action+':'+a.from+'>'+a.to+':'+a.actor);
// v4 variance current vs previous per employee + branch
const vEmps=[
 {id:'v1',code:'V1',name:'A',branch:'North',department:'D',baseSalary:10000,workDays:30,bonus:0,overtime:0,bankName:'B',bankAccount:'EG1'},
 {id:'v2',code:'V2',name:'C',branch:'North',department:'D',baseSalary:10000,workDays:30,bonus:0,overtime:0,bankName:'',bankAccount:''},
 {id:'v3',code:'V3',name:'E',branch:'South',department:'D',baseSalary:5000,workDays:30,bonus:0,overtime:0,bankName:'B',bankAccount:'EG3'}];
const vEntries=[
 {id:'c1',employeeId:'v1',type:'advance',amount:1000,branchTaken:'North',date:'2026-12-05',status:'approved'},
 {id:'c2',employeeId:'v2',type:'deduction',amount:500,branchTaken:'North',date:'2026-12-05',status:'approved'},
 {id:'p1',employeeId:'v1',type:'advance',amount:3000,branchTaken:'North',date:'2026-11-05',status:'approved'}];
const vInputs={'2026-12':{v1:{workDays:30,bonus:2000,overtime:0},v2:{workDays:30,bonus:0,overtime:0},v3:{workDays:30,bonus:0,overtime:0}},
               '2026-11':{v1:{workDays:30,bonus:0,overtime:0},v2:{workDays:30,bonus:0,overtime:0},v3:{workDays:15,bonus:0,overtime:0}}};
const vr=varianceReport(vEmps,vEntries,{standardDays:30,advanceWarnPct:50,varianceThresholdPct:10},
  '2026-12',vInputs,null,{v1:'مكافأة استثنائية','branch:North':'سبب فرع'});
out.vrPrev=vr.prevPeriod; out.vrRows=vr.rows.map(r=>[r.employee.code,r.current.gross,r.current.advances,
  r.current.deductions,r.current.net,r.previous.net,r.change.net,r.netChangePct,r.flagged,r.reason]);
out.vrBranches=vr.branches.map(r=>[r.name,r.current.net,r.previous.net,r.change.net,r.flagged,r.reason]);
out.vrFlagged=vr.flaggedCount;
const vrHigh=varianceReport(vEmps,vEntries,{standardDays:30},'2026-12',vInputs,100,{});
out.vrHighFlagged=vrHigh.flaggedCount;
// v4 bank transfer: approved/locked only, exceptions, total check
let meta2={}; transitionPeriod(meta2,'2026-12','prepare','Prep','','t1');
transitionPeriod(meta2,'2026-12','review','Rev','','t2');
out.bankDraft=bankTransfer(vEmps,vEntries,{standardDays:30},'2026-12',vInputs,meta2);
transitionPeriod(meta2,'2026-12','approve','Boss','','t3');
out.bank=bankTransfer(vEmps,vEntries,{standardDays:30},'2026-12',vInputs,meta2);
out.bankCsv=buildBankTransferCSV(out.bank);
// v4 migration of old backup (no bank/periodMeta/audit fields)
const oldState={mode:'real',period:'2026-11',settings:{standardDays:30,advanceWarnPct:50},
  employees:[{id:'o1',code:'O1',name:'Old',branch:'A',department:'D',job:'',baseSalary:9000,workDays:30,bonus:0,overtime:0}],
  entries:[{id:'oe1',employeeId:'o1',type:'advance',amount:1000,branchTaken:'A',date:'2026-11-03',note:'x'}]};
out.migrated=migrateLegacyState(JSON.parse(JSON.stringify(oldState)));
out.migratedValid=validateStateData(out.migrated).length;
// v4 import bank headers Arabic + English
const impBankAr=mapImportRows([
 ['الكود','الاسم','الفرع','القسم','المرتب الأساسي','أيام العمل','اسم البنك','رقم الحساب'],
 ['B1','موظف','فرع أ','قسم أ','9000','30','بنك تجريبي','EG999']],uidFn);
out.impBankAr=[impBankAr.employees[0].bankName,impBankAr.employees[0].bankAccount];
const impBankEn=mapImportRows([
 ['code','name','branch','department','base_salary','work_days','bank_name','iban'],
 ['B2','Emp','A','D','9000','30','Test Bank','EG888']],uidFn);
out.impBankEn=[impBankEn.employees[0].bankName,impBankEn.employees[0].bankAccount];
// v5 advance control center: aging / overdue / forecast / balances
const cEmps=[
 {id:'c1',code:'C1',name:'One',branch:'North',department:'D',baseSalary:10000},
 {id:'c2',code:'C2',name:'Two',branch:'South',department:'D',baseSalary:5000},
 {id:'c3',code:'C3',name:'Three',branch:'South',department:'D',baseSalary:8000}];
const cReqs=[
 {id:'r1',employeeId:'c1',status:'disbursed',schedule:[
   {period:'2026-09',amount:1000,cashPaid:200,applied:300,held:false},
   {period:'2026-11',amount:1000,cashPaid:0,applied:0,held:false},
   {period:'2026-12',amount:1000,cashPaid:0,applied:400,held:false},
   {period:'2027-01',amount:1000,cashPaid:0,applied:0,held:true},
   {period:'2027-02',amount:1000,cashPaid:0,applied:0,held:false},
   {period:'2027-08',amount:2000,cashPaid:0,applied:0,held:false}]},
 {id:'r2',employeeId:'c2',status:'disbursed',schedule:[
   {period:'2026-10',amount:3000,cashPaid:0,applied:0,held:true},
   {period:'2027-03',amount:4000,cashPaid:0,applied:0,held:false}]},
 {id:'r3',employeeId:'c3',status:'requested',schedule:[
   {period:'2026-01',amount:9999,cashPaid:0,applied:0,held:false}]},
 {id:'r4',employeeId:'c3',status:'closed',schedule:[
   {period:'2026-01',amount:500,cashPaid:0,applied:0,held:false}]},
 {id:'r5',employeeId:'c3',status:'disbursed',schedule:[
   {period:'2026-12',amount:500,cashPaid:500,applied:0,held:false}]}];
const acc=advanceControlCenter(cEmps,cReqs,'2026-12',{balanceAlertPct:100});
out.accBuckets=acc.buckets.map(b=>[b.key,b.count,b.amount]);
out.accOverdue=acc.overdue.map(r=>[r.period,r.remaining,r.monthsOverdue,r.bucket]);
out.accForecast=acc.forecast.map(r=>[r.period,r.scheduled,r.overdueCarried,r.held,r.totalExpected,r.count]);
out.accBalances=acc.balances.map(r=>[r.code,r.balance,r.balancePct,r.nextDuePeriod,
  r.nextDueAmount,r.overdueAmount,r.heldAmount,r.alertCodes]);
out.accTotals=acc.totals;
out.accThreshold50=employeeAdvanceBalances(cEmps,cReqs,'2026-12',{balanceAlertPct:50})
  .map(r=>[r.code,r.alertCodes]);
out.periodDiffs=[periodDiffMonths('2026-11','2026-12'),periodDiffMonths('2026-12','2026-12'),
  periodDiffMonths('2027-02','2026-12'),periodDiffMonths('bad','2026-12')];
const seedAcc=advanceControlCenter(SEED.employees,SEED.advanceRequests,'2026-12',SEED.settings);
out.seedAcc=[seedAcc.totals.balances,seedAcc.totals.notYetDue,seedAcc.totals.overdue,
  seedAcc.totals.forecastTotal,seedAcc.totals.checkDiff,
  seedAcc.balances.map(r=>[r.code,r.balance,r.balancePct,r.nextDuePeriod,r.alertCodes]),
  seedAcc.forecast.map(r=>r.totalExpected)];
out.badBalanceAlertErrs=validateStateData({employees:SEED.employees,entries:SEED.entries,
  settings:{standardDays:30,balanceAlertPct:-1},period:'2026-12'}).length;
// v6 pre-release control: duplicate bank, movers, five exception types, clearances
const dEmps=[
 {id:'d1',code:'D1',name:'One',branch:'North',department:'D',baseSalary:10000,workDays:30,bonus:0,overtime:0,bankName:'B',bankAccount:' eg-123 '},
 {id:'d2',code:'D2',name:'Two',branch:'North',department:'D',baseSalary:10000,workDays:30,bonus:0,overtime:0,bankName:'B',bankAccount:'EG 123'},
 {id:'d3',code:'D3',name:'Three',branch:'South',department:'D',baseSalary:5000,workDays:30,bonus:0,overtime:0,bankName:'',bankAccount:''},
 {id:'d4',code:'D4',name:'Four',branch:'South',department:'D',baseSalary:5000,workDays:30,bonus:0,overtime:0,bankName:'',bankAccount:'  '},
 {id:'d5',code:'D5',name:'Five',branch:'South',department:'D',baseSalary:4000,workDays:30,bonus:0,overtime:0,bankName:'B',bankAccount:'EG999'}];
const dEntries=[{id:'x1',employeeId:'d5',type:'advance',amount:5000,branchTaken:'South',date:'2026-12-05',status:'approved'}];
const dInputs={'2026-11':{d1:{workDays:15,bonus:0,overtime:0}}};
let meta3={}; transitionPeriod(meta3,'2026-12','prepare','Prep','','t1');
transitionPeriod(meta3,'2026-12','review','Rev','','t2');
transitionPeriod(meta3,'2026-12','approve','Boss','','t3');
out.normAcct=[normalizeBankAccount(' eg-123 '),normalizeBankAccount('EG 123'),normalizeBankAccount('  ')];
out.dupBank=bankTransfer(dEmps,dEntries,{standardDays:30},'2026-12',dInputs,meta3);
const ctrl=preReleaseControl(dEmps,dEntries,{standardDays:30,varianceThresholdPct:10},
  '2026-12',dInputs,meta3,{},{});
out.ctrl=ctrl;
out.ctrlTypes=ctrl.exceptions.map(x=>x.type).sort();
out.ctrlKeys=ctrl.exceptions.map(x=>x.key);
const ctrlIncomplete=preReleaseControl(dEmps,dEntries,{standardDays:30,varianceThresholdPct:10},
  '2026-12',dInputs,meta3,{},{
    'missing-bank:d3':{by:'Boss',note:'',at:'2027-01-02'},
    'missing-bank:d4':{by:'',note:'سبب',at:'2027-01-02'},
    'duplicate-bank:EG123':{by:'Boss',note:'حساب عائلة موثق',at:'2027-01-02'}});
out.ctrlIncomplete={open:ctrlIncomplete.openCount,cleared:ctrlIncomplete.clearedCount,
  ready:ctrlIncomplete.readyForApproval,
  d3:ctrlIncomplete.exceptions.filter(x=>x.key==='missing-bank:d3')[0].cleared,
  dup:ctrlIncomplete.exceptions.filter(x=>x.key==='duplicate-bank:EG123')[0]};
const allClear={}; ctrl.exceptions.forEach(x=>{allClear[x.key]={by:'Boss',note:'راجعت وقبلت',at:'2027-01-02T10:00:00Z'};});
const ctrlAll=preReleaseControl(dEmps,dEntries,{standardDays:30,varianceThresholdPct:10},
  '2026-12',dInputs,meta3,{},allClear);
out.ctrlAll={open:ctrlAll.openCount,cleared:ctrlAll.clearedCount,ready:ctrlAll.readyForApproval};
// movers ordering + unexplained/unchanged on the v4 variance fixture
const ctrlMovers=preReleaseControl(vEmps,vEntries,{standardDays:30,varianceThresholdPct:10},
  '2026-12',vInputs,meta2,{v1:'مكافأة استثنائية'},{});
out.ctrlMovers={movers:ctrlMovers.movers.map(m=>[m.code,m.changeNet,m.explained]),
  unexplained:ctrlMovers.unexplainedCount,unchanged:ctrlMovers.unchangedCount,
  keys:ctrlMovers.exceptions.map(x=>x.key)};
const ctrlNoReason=preReleaseControl(vEmps,vEntries,{standardDays:30,varianceThresholdPct:10},
  '2026-12',vInputs,meta2,{},{});
out.ctrlNoReasonKeys=ctrlNoReason.exceptions.map(x=>x.key);
// old JSON backup (version 5, no controlClearances) still accepted + migrated
const oldPayload={app:'payroll-advances-control',version:5,
  state:JSON.parse(JSON.stringify(oldState))};
out.oldBackupValid=validateStateData(migrateLegacyState(oldPayload.state)).length;
out.oldBackupClearances=oldPayload.state.controlClearances;
// export sheet rows: indicators, exceptions, tie-out zero
out.preSheetRows=preReleaseSheetRows(ctrl);
out.seedControl=preReleaseControl(SEED.employees,SEED.entries,SEED.settings,
  '2026-12',{},{},{},{});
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
    check("js v4: period flow prepare/review/approve/lock + approver != preparer",
          o["tPrepare"]["ok"] and not o["tReviewEarly"]["ok"] and o["tReview"]["ok"]
          and not o["tApproveSelf"]["ok"] and o["tApprove"]["ok"] and o["tLock"]["ok"])
    check("js v4: lock blocks edits, unlock needs reason and returns to draft",
          o["locked"] is True and bool(o["lockEditError"]) and o["canEditLocked"] is False
          and not o["tUnlockNoReason"]["ok"] and o["tUnlock"]["ok"]
          and o["afterUnlock"] == "draft")
    check("js v4: audit trail entries",
          o["auditTrail"] == ["prepare:draft>prepared:Ahmed",
                              "review:prepared>reviewed:Reviewer",
                              "approve:reviewed>approved:Boss",
                              "lock:approved>locked:Boss",
                              "unlock:locked>draft:Boss"], str(o["auditTrail"]))
    check("js v4: variance per employee calc + flag + reason",
          o["vrPrev"] == "2026-11"
          and o["vrRows"][0][:8] == ["V1", 12000, 1000, 0, 11000, 7000, 4000, 57.14]
          and o["vrRows"][0][8] is True and o["vrRows"][0][9] == "مكافأة استثنائية"
          and o["vrRows"][1][8] is False, str(o["vrRows"]))
    check("js v4: variance per branch + editable threshold",
          o["vrBranches"][0][0] == "North" and approx(o["vrBranches"][0][1], 20500)
          and approx(o["vrBranches"][0][2], 17000) and o["vrBranches"][0][5] == "سبب فرع"
          and o["vrFlagged"] == 2 and o["vrHighFlagged"] == 0, str(o["vrBranches"]))
    check("js v4: bank transfer only approved/locked",
          o["bankDraft"]["ok"] is False and bool(o["bankDraft"]["error"])
          and o["bank"]["ok"] is True and o["bankBeforeLock"]["ok"] is True)
    check("js v4: bank total + exceptions = payroll net, missing bank exception",
          approx(o["bank"]["total"], 16000) and approx(o["bank"]["exceptionsTotal"], 9500)
          and approx(o["bank"]["payrollNetTotal"], 25500)
          and approx(o["bank"]["checkDiff"], 0)
          and len(o["bank"]["rows"]) == 2 and len(o["bank"]["exceptions"]) == 1
          and o["bank"]["exceptions"][0]["code"] == "V2"
          and "بيانات بنكية ناقصة" in o["bank"]["exceptions"][0]["reason"],
          str(o["bank"]))
    check("js v4: bank CSV total/exception/check rows",
          "transfer,V1" in o["bankCsv"] and "total,,,,,16000" in o["bankCsv"]
          and "exception,V2" in o["bankCsv"] and "difference=0" in o["bankCsv"])
    check("js v4: old backup migration preserves data + adds defaults",
          o["migrated"]["employees"][0]["name"] == "Old"
          and o["migrated"]["employees"][0]["bankAccount"] == ""
          and o["migrated"]["periodMeta"] == {} and o["migrated"]["auditLog"] == []
          and o["migrated"]["settings"]["varianceThresholdPct"] == 10
          and o["migrated"]["settings"]["balanceAlertPct"] == 100
          and o["migrated"]["entries"][0]["status"] == "approved"
          and o["migratedValid"] == 0, str(o["migrated"]))
    check("js v5: aging buckets incl held separate, non-disbursed excluded",
          o["accBuckets"] == [["notYetDue", 3, 7000], ["dueThisPeriod", 1, 600],
                              ["overdue1", 1, 1000], ["overdue2plus", 1, 500],
                              ["held", 2, 4000]], str(o["accBuckets"]))
    check("js v5: overdue list oldest first, held excluded",
          o["accOverdue"] == [["2026-09", 500, 3, "overdue2plus"],
                              ["2026-11", 1000, 1, "overdue1"]],
          str(o["accOverdue"]))
    check("js v5: 6-period forecast, overdue carried once, held separate",
          o["accForecast"] == [["2026-12", 600, 1500, 3000, 2100, 1],
                               ["2027-01", 0, 0, 1000, 0, 0],
                               ["2027-02", 1000, 0, 0, 1000, 1],
                               ["2027-03", 4000, 0, 0, 4000, 1],
                               ["2027-04", 0, 0, 0, 0, 0],
                               ["2027-05", 0, 0, 0, 0, 0]],
          str(o["accForecast"]))
    check("js v5: per-employee balance vs salary + next due + alerts",
          o["accBalances"] == [["C2", 7000, 140, "2027-03", 4000, 0, 3000,
                                ["overThreshold", "held"]],
                               ["C1", 6100, 61, "2026-09", 500, 1500, 1000,
                                ["overdue", "held"]]],
          str(o["accBalances"]))
    check("js v5: portfolio totals + zero checks + beyond horizon",
          approx(o["accTotals"]["scheduleRemaining"], 13100)
          and approx(o["accTotals"]["balances"], 13100)
          and approx(o["accTotals"]["checkDiff"], 0)
          and approx(o["accTotals"]["forecastTotal"], 7100)
          and approx(o["accTotals"]["beyondHorizon"], 2000)
          and approx(o["accTotals"]["forecastCheckDiff"], 0)
          and o["accTotals"]["alertEmployees"] == 2, str(o["accTotals"]))
    check("js v5: editable threshold changes alert + period diffs",
          o["accThreshold50"][1] == ["C1", ["overThreshold", "overdue", "held"]]
          and o["periodDiffs"] == [1, 0, -2, None], str(o["accThreshold50"]))
    check("js v5: seed control center clean, forecast Jan-Mar",
          o["seedAcc"][:5] == [6000, 6000, 0, 6000, 0]
          and o["seedAcc"][5] == [["E01", 6000, 42.86, "2027-01", []]]
          and o["seedAcc"][6] == [0, 2000, 2000, 2000, 0, 0], str(o["seedAcc"]))
    check("js v5: invalid balance-alert setting rejected",
          o["badBalanceAlertErrs"] >= 1)
    check("js v4: import bank headers Arabic + English/IBAN",
          o["impBankAr"] == ["بنك تجريبي", "EG999"]
          and o["impBankEn"] == ["Test Bank", "EG888"])
    check("js v6: account normalization spaces/hyphens/case, empty stays empty",
          o["normAcct"] == ["EG123", "EG123", ""])
    check("js v6: duplicate bank rows to exceptions, never transfer, checkDiff 0",
          [r["code"] for r in o["dupBank"]["rows"]] == []
          and sorted(r["code"] for r in o["dupBank"]["exceptions"])
              == ["D1", "D2", "D3", "D4", "D5"]
          and all("مستخدم لاكتر من موظف" in r["reason"]
                  for r in o["dupBank"]["exceptions"] if r["code"] in ("D1", "D2"))
          and all("مكرر" not in r["reason"]
                  for r in o["dupBank"]["exceptions"] if r["code"] in ("D3", "D4"))
          and approx(o["dupBank"]["checkDiff"], 0)
          and approx(o["dupBank"]["total"] + o["dupBank"]["exceptionsTotal"],
                     o["dupBank"]["payrollNetTotal"]), str(o["dupBank"]))
    check("js v6: five exception types with stable keys, one duplicate item",
          sorted(set(o["ctrlTypes"])) == ["duplicate-bank", "missing-bank",
              "nonpositive-net", "recovery-over-gross", "unexplained-mover"]
          and o["ctrlKeys"].count("duplicate-bank:EG123") == 1
          and "missing-bank:d3" in o["ctrlKeys"]
          and "nonpositive-net:d5" in o["ctrlKeys"]
          and "recovery-over-gross:d5" in o["ctrlKeys"]
          and any(k.startswith("unexplained-mover:") for k in o["ctrlKeys"]),
          str(o["ctrlKeys"]))
    dup_item = [x for x in o["ctrl"]["exceptions"]
                if x["type"] == "duplicate-bank"][0]
    check("js v6: duplicate item carries employee codes + tie-out zero",
          dup_item["employeeCodes"] == ["D1", "D2"]
          and approx(o["ctrl"]["checkDiff"], 0)
          and approx(o["ctrl"]["transferTotal"], o["dupBank"]["total"])
          and o["ctrl"]["readyForApproval"] is False
          and o["ctrl"]["openCount"] == len(o["ctrl"]["exceptions"]))
    check("js v6: incomplete clearance stays open, complete closes",
          o["ctrlIncomplete"]["d3"] is False
          and o["ctrlIncomplete"]["dup"]["cleared"] is True
          and o["ctrlIncomplete"]["dup"]["clearedBy"] == "Boss"
          and o["ctrlIncomplete"]["cleared"] == 1
          and o["ctrlIncomplete"]["ready"] is False, str(o["ctrlIncomplete"]))
    check("js v6: all complete clearances -> readyForApproval",
          o["ctrlAll"]["open"] == 0 and o["ctrlAll"]["ready"] is True
          and o["ctrlAll"]["cleared"] == len(o["ctrl"]["exceptions"]))
    check("js v6: movers sorted by abs change, unexplained + unchanged counts",
          o["ctrlMovers"]["movers"] == [["V1", 4000, True], ["V3", 2500, False]]
          and o["ctrlMovers"]["unexplained"] == 1
          and o["ctrlMovers"]["unchanged"] == 1, str(o["ctrlMovers"]))
    check("js v6: written variance reason removes unexplained-mover item",
          "unexplained-mover:v1" in o["ctrlNoReasonKeys"]
          and "unexplained-mover:v1" not in o["ctrlMovers"]["keys"]
          and "unexplained-mover:v3" in o["ctrlMovers"]["keys"])
    check("js v6: old state/backup migration adds controlClearances {}",
          o["migrated"]["controlClearances"] == {}
          and o["oldBackupValid"] == 0 and o["oldBackupClearances"] == {})
    check("js v6: export sheet rows indicators/exceptions/tie-out zero",
          any(r[0] == "مؤشر" and r[1] == "جاهز للاعتماد" for r in o["preSheetRows"])
          and any(r[1] == "duplicate-bank:EG123" and r[6] == "مفتوح"
                  for r in o["preSheetRows"])
          and o["preSheetRows"][-1][5] == 0
          and o["preSheetRows"][-1][6] == "✓ صفر", str(o["preSheetRows"][-1]))
    check("js v6: SAMPLE control tie-out zero, totals unchanged",
          approx(o["seedControl"]["checkDiff"], 0)
          and approx(o["seedControl"]["payrollNetTotal"], 90870)
          and approx(o["seedGross"], 132670) and approx(o["seedNet"], 90870))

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
check("csv v4: bank columns, 2 employees missing account as exception examples",
      all("bank_name" in r and "bank_account" in r for r in rows)
      and sum(1 for r in emps if not r["bank_account"]) == 2
      and all(r["bank_account"].startswith("EG00SAMPLE") for r in emps if r["bank_account"]))
check("csv v2: status+period columns",
      all(r["status"] == "approved" and r["period"] == "2026-12" for r in ents))

# ------------------------------------------------------------------ workbook
try:
    from openpyxl import load_workbook
    wb = load_workbook(os.path.join(ROOT, "payroll-advances-control.xlsx"))
    expected = ["شرح", "إعدادات", "موظفون", "سلف وخصومات", "كشف مرتبات", "ملخص فروع", "طلبات سلف واسترداد", "مقارنة الفترات", "تحويل بنكي", "مركز متابعة السلف", "رقابة قبل الصرف", "فحص الفروق"]
    check("xlsx: 12 Arabic sheets", wb.sheetnames == expected, str(wb.sheetnames))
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
          and led["K2"].value == "الفترة" and "TEXT" in led_formulas and "yyyy-mm" in led_formulas)
    adv_ws = wb["طلبات سلف واسترداد"]
    adv_formulas = " ".join(str(c.value) for row in adv_ws.iter_rows() for c in row
                            if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx v3: advance sheet guard formulas + policy settings",
          wb["إعدادات"]["B6"].value == 50 and wb["إعدادات"]["B7"].value == 20
          and "إعدادات!$B$6" in adv_formulas and "إعدادات!$B$7" in adv_formulas
          and adv_ws["D3"].value == "مصروفة")
    var_ws = wb["مقارنة الفترات"]
    var_formulas = " ".join(str(c.value) for row in var_ws.iter_rows() for c in row
                            if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx v4: variance sheet formulas + threshold setting + reason column",
          wb["إعدادات"]["B9"].value == 10 and "إعدادات!$B$9" in var_formulas
          and var_ws["R2"].value == "سبب التغير" and "SUMIFS" in var_formulas)
    bank_ws = wb["تحويل بنكي"]
    bank_formulas = " ".join(str(c.value) for row in bank_ws.iter_rows() for c in row
                             if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx v4: bank sheet exceptions + employee bank columns",
          emp_ws["J2"].value.startswith("اسم البنك") and emp_ws["K3"].value == "EG00SAMPLE0001"
          and "بيانات بنكية ناقصة" in bank_formulas and "SUMPRODUCT" in bank_formulas)
    ctrl_ws = wb["مركز متابعة السلف"]
    ctrl_formulas = " ".join(str(c.value) for row in ctrl_ws.iter_rows() for c in row
                             if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx v5: control sheet aging/forecast/balance live formulas",
          wb["إعدادات"]["B14"].value == 100
          and "إعدادات!$B$14" in ctrl_formulas
          and ctrl_formulas.count("SUMIFS") >= 20
          and ctrl_formulas.count("COUNTIFS") >= 10
          and "مفتاح المستحق التالي" in str(ctrl_ws["N47"].value) and "SUMPRODUCT" in ctrl_formulas
          and ctrl_ws["A4"].value == "غير مستحق بعد"
          and ctrl_ws["A8"].value == "موقوف"
          and ctrl_ws["D48"].value == "2027-01"
          and ctrl_ws["H48"].value == "لا", ctrl_formulas[:300])
    pre_ws = wb["رقابة قبل الصرف"]
    pre_formulas = " ".join(str(c.value) for row in pre_ws.iter_rows() for c in row
                            if isinstance(c.value, str) and c.value.startswith("="))
    check("xlsx v6: pre-release live formulas normalized COUNTIF + flags",
          "SUBSTITUTE" in pre_formulas and "UPPER" in pre_formulas
          and pre_formulas.count("COUNTIF") >= 10
          and "مقارنة الفترات" in pre_formulas
          and "تحويل بنكي" in pre_formulas
          and pre_ws["A27"].value == "بدون حساب بنكي"
          and pre_ws["A29"].value == "حساب بنكي مكرر بين موظفين")
    check("xlsx v6: manual clearance columns yellow, bank duplicate helper",
          pre_ws["D27"].fill.fgColor.rgb.endswith("FFF3B0")
          and pre_ws["E27"].fill.fgColor.rgb.endswith("FFF3B0")
          and pre_ws["G27"].fill.fgColor.rgb.endswith("FFF3B0")
          and "SUBSTITUTE" in bank_formulas and "COUNTIF" in bank_formulas
          and "مستخدم لاكتر من موظف" in bank_formulas
          and wb.properties.title.startswith("PayrollDesk v6"))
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
            chk = wb2["فحص الفروق"]
            diffs = [chk.cell(row=r, column=2).value for r in range(3, 18)]
            check("libreoffice: all check diffs recalc to 0",
                  all(approx(d, 0) for d in diffs), str(diffs))
            statuses = [chk.cell(row=r, column=3).value for r in range(3, 18)]
            check("libreoffice: all check statuses ✓ صفر",
                  all(s == "✓ صفر" for s in statuses), str(statuses))
            pay2 = wb2["كشف مرتبات"]
            # total row = 3 + 20 capacity rows = 23; J gross, N deductions, O net
            adv2 = wb2["طلبات سلف واسترداد"]
            check("libreoffice: advance balance due guard",
                  approx(adv2["L3"].value,6000) and approx(adv2["M3"].value,0)
                  and approx(adv2["N3"].value,0), f"{adv2['L3'].value} {adv2['M3'].value} {adv2['N3'].value}")
            var2 = wb2["مقارنة الفترات"]
            bank2 = wb2["تحويل بنكي"]
            check("libreoffice v4: variance totals + bank check diff zero",
                  approx(var2["G23"].value, 90870)
                  and approx(bank2["E25"].value, 0)
                  and bank2["F23"].value is not None
                  and bank2["F23"].value < 90870,
                  f"varNet={var2['G23'].value} bankCheck={bank2['E25'].value} transfer={bank2['F23'].value}")
            ctrl2 = wb2["مركز متابعة السلف"]
            check("libreoffice v5: aging + forecast + balance recalc",
                  approx(ctrl2["C4"].value, 6000) and approx(ctrl2["C9"].value, 6000)
                  and ctrl2["B9"].value == 3
                  and str(ctrl2["A13"].value)[:7] == "2026-12"
                  and approx(ctrl2["B14"].value, 2000)
                  and approx(ctrl2["E19"].value, 6000)
                  and approx(ctrl2["E24"].value, 6000)
                  and approx(ctrl2["F24"].value, 6000 / 14000)
                  and str(ctrl2["I24"].value)[:7] == "2027-01"
                  and approx(ctrl2["J24"].value, 2000)
                  and approx(ctrl2["I78"].value, 6000)
                  and ctrl2["J48"].value == "غير مستحق بعد",
                  f"aging={ctrl2['C4'].value}/{ctrl2['C9'].value} fc={ctrl2['A13'].value}/{ctrl2['E19'].value} "
                  f"bal={ctrl2['E24'].value}/{ctrl2['F24'].value} next={ctrl2['I24'].value}/{ctrl2['J24'].value}")
            pre2 = wb2["رقابة قبل الصرف"]
            check("libreoffice v6: pre-release counts + tie-out zero recalc",
                  approx(pre2["C27"].value, 2)      # missing bank E07/E12
                  and approx(pre2["C28"].value, 1)  # non-positive net E07
                  and approx(pre2["C29"].value, 0)  # no duplicate SAMPLE account
                  and approx(pre2["C31"].value, 1)  # deductions over gross E07
                  and pre2["C39"].value == "لا"     # open items remain
                  and approx(pre2["C43"].value, 0)  # tie-out check
                  and pre2["D43"].value == "✓ صفر"
                  and approx(pre2["C40"].value + pre2["C41"].value, 90870),
                  f"missing={pre2['C27'].value} nonpos={pre2['C28'].value} "
                  f"dup={pre2['C29'].value} recovery={pre2['C31'].value} "
                  f"ready={pre2['C39'].value} check={pre2['C43'].value}")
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


# ---------- dates + Excel/CSV round-trip (export -> re-import, totals) ----------
check("no Arabic diacritics (shadda/tanween) in app text",
      not re.search(r"[\u064b-\u0652\u0670]", html))
check("plain labels (no حارس/متناسب jargon)",
      "حماية الحد الأدنى للصافي" in html and "حارس صافي" not in html
      and "المرتب عن أيام العمل" in html)
_pure = re.search(r"/\*PURE-BEGIN\*/(.*)/\*PURE-END\*/", html, re.S)
if _pure:
    rt_js = _pure.group(1) + """
const out={};
out.fmt=fmtDMY("2026-12-05"); out.fmtMonth=fmtMonth("2026-12");
out.parseDMY=parseAnyDate("05/12/2026"); out.parseISO=parseAnyDate("2026-12-05");
out.parseSerial=parseAnyDate(46361); out.parseDateTime=parseAnyDate("2026-12-05T00:00:00.000");
out.parseBad=parseAnyDate("31/02/2026");
let n=0; const uid=p=>p+(++n);
// Arabic headers + DMY dates, unified employees + entries
const arRows=[["نوع السجل","الكود","الاسم","الفرع","القسم","الوظيفة","المرتب الأساسي","أيام العمل","المكافأة","الإضافي","كود الموظف","نوع القيد","الحالة","القيمة","فرع الصرف","التاريخ","الفترة","ملاحظة"],
 ["موظف","E01","موظف SAMPLE","الفرع الرئيسي","التشغيل","مشرف",10000,30,500,0,"","","","","","","12/2026",""],
 ["موظف","E02","موظفة SAMPLE","الفرع الرئيسي","المبيعات","مسؤول",8000,28,0,200,"","","","","","","12/2026",""],
 ["قيد","","","","","","","","","","E01","سلفة","معتمدة",1500,"الفرع الرئيسي","05/12/2026","12/2026","سلفة SAMPLE"],
 ["قيد","","","","","","","","","","E02","خصم","معتمدة",300,"الفرع الرئيسي","46361","12/2026","خصم SAMPLE"],
 ["قيد","","","","","","","","","","E01","سلفة مرحلة","معتمدة",700,"الفرع الرئيسي","2026-12-07T00:00:00.000","12/2026","مرحلة SAMPLE"]];
const ar=mapImportRows(arRows,uid);
out.arabic={employees:ar.employees.length,entries:ar.entries.length,errors:ar.errors,
  dates:ar.entries.map(e=>e.date),periods:ar.entries.map(e=>e.period),
  total:ar.entries.reduce((a,e)=>a+e.amount,0),
  base:ar.employees.reduce((a,e)=>a+e.baseSalary,0)};
// English headers + ISO
const en=mapImportRows([["record_type","code","name","branch","department","job","base_salary","work_days","bonus","overtime","employee_code","entry_type","status","amount","branch_taken","date","period","note"],
 ["employee","E01","Emp SAMPLE","Main","Ops","Sup",10000,30,0,0,"","","","","","","2026-12",""],
 ["entry","","","","","","","","","","E01","advance","approved",900,"Main","2026-12-05","2026-12","SAMPLE"]],uid);
out.english={employees:en.employees.length,entries:en.entries.length,errors:en.errors,
  date:en.entries[0]&&en.entries[0].date,total:en.entries.reduce((a,e)=>a+e.amount,0)};
// Excel export (entries sheet, real date cells) -> re-import entries-only
const sheet={name:"سجل السلف والخصومات",
  headers:["التاريخ","الفترة","الكود","الاسم","النوع","النوع الفرعي","الحالة","القيمة","فرع الصرف","من فرع تاني","ملاحظة"],
  rows:ar.entries.map(e=>{const emp=ar.employees.filter(x=>x.id===e.employeeId)[0];
    return [e.date,fmtMonth(e.period),emp.code,emp.name,
      e.type==="advance"?"سلفة":e.type==="deduction"?"خصم":"سلفة مرحلة","",
      "معتمدة",e.amount,e.branchTaken,"",e.note];})};
const xml=buildSpreadsheetML([sheet],"PayrollDesk — مرتبات وسلف","فترة 12/2026 | SAMPLE");
out.xmlDateTime=(xml.match(/ss:Type="DateTime"/g)||[]).length;
out.xmlDateFmt=xml.includes('ss:Format="dd/mm/yyyy"');
out.xmlNumbers=(xml.match(/ss:Type="Number"/g)||[]).length;
const sheets=spreadsheetMLToSheets(xml);
const back=mapImportRows(sheets[0].rows.slice(2),uid);
out.excelAfter={entries:back.entries.length,errors:back.errors,
  total:back.entries.reduce((a,e)=>a+e.amount,0),
  dates:back.entries.map(e=>e.date)};
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        f = os.path.join(td, "rt.js")
        with open(f, "w", encoding="utf-8") as fh:
            fh.write(rt_js)
        r = subprocess.run(["node", f], capture_output=True, text=True)
    check("round-trip script runs", r.returncode == 0, r.stderr[:300])
    if r.returncode == 0:
        o = json.loads(r.stdout.strip().splitlines()[-1])
        print("ROUND-TRIP payroll:", json.dumps(o, ensure_ascii=False))
        check("date display DD/MM/YYYY + month MM/YYYY",
              o["fmt"] == "05/12/2026" and o["fmtMonth"] == "12/2026")
        check("import accepts DMY + ISO + Excel serial + DateTime, rejects 31/02",
              o["parseDMY"] == o["parseISO"] == o["parseSerial"] == o["parseDateTime"] == "2026-12-05"
              and o["parseBad"] == "", str(o))
        check("Arabic headers + DMY/serial/DateTime import totals",
              o["arabic"]["employees"] == 2 and o["arabic"]["entries"] == 3
              and not o["arabic"]["errors"]
              and o["arabic"]["dates"] == ["2026-12-05", "2026-12-05", "2026-12-07"]
              and o["arabic"]["periods"] == ["2026-12"] * 3
              and approx(o["arabic"]["total"], 2500) and approx(o["arabic"]["base"], 18000),
              str(o["arabic"]))
        check("English headers + ISO import",
              o["english"]["employees"] == 1 and o["english"]["entries"] == 1
              and o["english"]["date"] == "2026-12-05" and approx(o["english"]["total"], 900),
              str(o["english"]))
        check("Excel export real date cells dd/mm/yyyy + number cells",
              o["xmlDateTime"] == 3 and o["xmlDateFmt"] and o["xmlNumbers"] == 3, str(o))
        check("Excel export -> re-import entries totals match",
              o["excelAfter"]["entries"] == 3 and not o["excelAfter"]["errors"]
              and approx(o["excelAfter"]["total"], o["arabic"]["total"])
              and o["excelAfter"]["dates"] == o["arabic"]["dates"], str(o["excelAfter"]))
# workbook date cells are real dates formatted dd/mm/yyyy, no text dates
_wb = load_workbook(os.path.join(ROOT, "payroll-advances-control.xlsx"))
_date_cells = [c for s in _wb.sheetnames for row in _wb[s].iter_rows() for c in row
               if c.data_type == "d"]
_text_dates = [c for s in _wb.sheetnames for row in _wb[s].iter_rows() for c in row
               if isinstance(c.value, str)
               and re.fullmatch(r"\d{4}-\d{2}-\d{2}", c.value.strip())]
check("workbook real date cells dd/mm/yyyy, no ISO text dates",
      len(_date_cells) >= 14 and not _text_dates
      and all(c.number_format == "dd/mm/yyyy" for c in _date_cells),
      f"dates={len(_date_cells)} text={len(_text_dates)}")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", "; ".join(FAILURES))
sys.exit(1 if FAIL else 0)

