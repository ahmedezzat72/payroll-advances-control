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
      not re.search(r'(src|href)\s*=\s*"https?://', html))
check("html: SAMPLE marked", html.count("SAMPLE") >= 10)
check("html: legal disclaimer present",
      "لا يحسب" in html and "التأمينات الاجتماعية" in html)
check("html: no forbidden claims",
      not re.search(r"Odoo|SAP|QuickBooks|Xero|Power BI|POS", html))
check("html: localStorage + CSV + print + payslip hooks",
      all(k in html for k in ["localStorage", "btn-export-data", "file-import",
                              "printing-payslip", "@media print"]))
check("readme: placeholder demo marked unpublished",
      "https://ahmedezzat72.github.io/payroll-advances-control/" in readme
      and "PLACEHOLDER" in readme)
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
const js = html.match(/<script>([\s\S]*)<\/script>/)[1];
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

# ------------------------------------------------------------------ workbook
try:
    from openpyxl import load_workbook
    wb = load_workbook(os.path.join(ROOT, "payroll-advances-control.xlsx"))
    expected = ["شرح", "إعدادات", "موظفون", "سلف وخصومات", "كشف مرتبات", "ملخص فروع", "فحوصات"]
    check("xlsx: 7 Arabic sheets", wb.sheetnames == expected, str(wb.sheetnames))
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
            diffs = [chk.cell(row=r, column=2).value for r in range(3, 11)]
            check("libreoffice: all check diffs recalc to 0",
                  all(approx(d, 0) for d in diffs), str(diffs))
            statuses = [chk.cell(row=r, column=3).value for r in range(3, 11)]
            check("libreoffice: all check statuses ✓ صفر",
                  all(s == "✓ صفر" for s in statuses), str(statuses))
            pay2 = wb2["كشف مرتبات"]
            # total row = 3 + 20 capacity rows = 23; J gross, N deductions, O net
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
