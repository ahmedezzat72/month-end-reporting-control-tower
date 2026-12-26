#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for the Month-End Reporting Control Tower suite (SAMPLE data).

Verifies: seed KPIs reconcile across web/Excel/CSV/preview/README,
zero-difference checks, JS logic executed in Node (when available),
Excel structure/formulas/RTL/print/validations, LibreOffice recalculation
(when available), responsive + no-CDN web requirements, and a
forbidden-claims scan. Run: python3 tests/run_tests.py
"""
import csv
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES = []
CHECKS = 0


def check(name, cond, detail=""):
    global CHECKS
    CHECKS += 1
    if cond:
        print(f"  ok  {name}")
    else:
        FAILURES.append(name)
        print(f"FAIL  {name} {detail}")


# Expected SAMPLE seed KPIs (asOfDay=+1, threshold 15%, materiality 10,000 EGP)
EXP = dict(tasks=18, done=5, readiness=30.2, done_w=13, total_w=43,
           overdue=2, blocked=2, journals=10, posted=3, reviewed=3, draft=4,
           unbalanced=1, tb_flagged=4, tb_unexplained=3, pnl_unexplained=2,
           open_amount=116750, open_overdue=1, ev_missing=3, ev_received=4,
           ev_total=10, cal_submitted=5, cal_total=9, cal_on_time=44.4,
           attention=13)

# ---------------------------------------------------------------- files exist
for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "month-end-reporting-control-tower.xlsx"]:
    check(f"exists {f}", (ROOT / f).is_file())

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")
builder = (ROOT / "build_workbook.py").read_text(encoding="utf-8")

# ---------------------------------------------------------------- web seed
m = re.search(r"const SEED = (\{.*?\});\nconst KEY", html, re.S)
check("web SEED JSON found", bool(m))
seed = json.loads(m.group(1)) if m else {}
check("web settings", seed.get("asOfDay") == 1 and seed.get("thresholdPct") == 15
      and seed.get("materiality") == 10000)
check("web counts", len(seed["tasks"]) == EXP["tasks"]
      and len(seed["calendar"]) == EXP["cal_total"]
      and len(seed["journals"]) == EXP["journals"]
      and len(seed["tb"]) == 12 and len(seed["pnl"]) == 8
      and len(seed["openItems"]) == 8 and len(seed["evidence"]) == EXP["ev_total"])

asof, thr, mat = seed["asOfDay"], seed["thresholdPct"], seed["materiality"]
tasks = seed["tasks"]
tot_w = sum(t["weight"] for t in tasks)
done_w = sum(t["weight"] for t in tasks if t["status"] == "مكتملة")
check("readiness weighted", (done_w, tot_w) == (EXP["done_w"], EXP["total_w"])
      and abs(done_w / tot_w * 100 - EXP["readiness"]) < 0.05)
check("tasks done/overdue/blocked",
      sum(t["status"] == "مكتملة" for t in tasks) == EXP["done"]
      and sum(t["dueDay"] < asof and t["status"] != "مكتملة" for t in tasks) == EXP["overdue"]
      and sum(t["status"] == "محظورة" for t in tasks) == EXP["blocked"])
check("blocked tasks all name a blocker",
      all(t["blocker"].strip() for t in tasks if t["status"] == "محظورة"))
check("zero-diff task statuses",
      sum(sum(t["status"] == s for t in tasks)
          for s in ["لم تبدأ", "قيد التنفيذ", "مكتملة", "محظورة"]) - len(tasks) == 0)
check("zero-diff weights done+not-done",
      tot_w - done_w - sum(t["weight"] for t in tasks if t["status"] != "مكتملة") == 0)

journals = seed["journals"]
check("journal queue statuses",
      sum(j["status"] == "مُرحّلة" for j in journals) == EXP["posted"]
      and sum(j["status"] == "تمت مراجعتها" for j in journals) == EXP["reviewed"]
      and sum(j["status"] == "مسودة" for j in journals) == EXP["draft"])
check("exactly one unbalanced journal (SAMPLE alert)",
      sum(abs(j["debit"] - j["credit"]) > 0.005 for j in journals) == EXP["unbalanced"])
check("posted journals are balanced and reviewed",
      all(abs(j["debit"] - j["credit"]) <= 0.005 and j["reviewer"].strip()
          for j in journals if j["status"] == "مُرحّلة"))


def flagged(prior, current):
    pct = (current - prior) / abs(prior) * 100 if prior else (100 if current else 0)
    return abs(pct) >= thr and abs(current - prior) >= mat


tb_flag = [r for r in seed["tb"] if flagged(r["prior"], r["current"])]
check("tb flagged/unexplained", len(tb_flag) == EXP["tb_flagged"]
      and sum(not r["explanation"].strip() for r in tb_flag) == EXP["tb_unexplained"])
check("pnl unexplained variances",
      sum(flagged(r["budget"], r["actual"]) and not r["explanation"].strip()
          for r in seed["pnl"]) == EXP["pnl_unexplained"])
check("open items amount/overdue",
      sum(o["amount"] for o in seed["openItems"] if o["status"] != "مغلق") == EXP["open_amount"]
      and sum(o["dueDay"] < asof and o["status"] != "مغلق"
              for o in seed["openItems"]) == EXP["open_overdue"])
check("evidence missing/received",
      sum(e["status"] == "ناقص" for e in seed["evidence"]) == EXP["ev_missing"]
      and sum(e["status"] == "مستلم" for e in seed["evidence"]) == EXP["ev_received"])
check("zero-diff evidence statuses",
      sum(sum(e["status"] == s for e in seed["evidence"])
          for s in ["مستلم", "ناقص", "قيد المراجعة"]) - len(seed["evidence"]) == 0)
cal = seed["calendar"]
on_time = [c for c in cal if c["status"] == "تم التسليم"
           and c["submittedDay"] is not None and c["submittedDay"] <= c["dueDay"]]
check("calendar submitted/on-time",
      sum(c["status"] == "تم التسليم" for c in cal) == EXP["cal_submitted"]
      and abs(len(on_time) / len(cal) * 100 - EXP["cal_on_time"]) < 0.05)
check("attention total", EXP["overdue"] + EXP["blocked"] + EXP["tb_unexplained"]
      + EXP["pnl_unexplained"] + EXP["ev_missing"] + EXP["unbalanced"] == EXP["attention"])
check("evidence links point at real tasks",
      all(e["linkedTask"] in {t["id"] for t in tasks} for e in seed["evidence"]))

# ---------------------------------------------------------------- web requirements
for token, label in [
    ('lang="ar" dir="rtl"', "Arabic RTL"),
    ("viewport-fit=cover", "viewport-fit"),
    ("env(safe-area-inset-top)", "safe-area"),
    ("overflow-x:auto", "tables scroll in wrapper"),
    ("min-height:44px", "touch targets >=44px"),
    ("font-size:16px", "input font 16px (iOS zoom)"),
    ("@media (max-width:1024px)", "breakpoint 1024"),
    ("@media (max-width:820px)", "breakpoint 820"),
    ("@media (max-width:768px)", "breakpoint 768"),
    ("@media (max-width:390px)", "breakpoint 390"),
    ("@media (max-width:340px)", "small-phone breakpoint (320)"),
    ("@media print", "print CSS"),
    ("size:A4 landscape", "print A4"),
    ("localStorage", "localStorage persistence"),
    ("btn-reset", "reset SAMPLE"), ("btn-clear", "clear data"),
    ("btn-export", "CSV export"), ("btn-import", "CSV import"),
    ("f-search", "search filter"), ("f-branch", "branch filter"),
    ("f-owner", "owner filter"), ("f-status", "status filter"),
    ("f-asof", "as-of day setting"), ("f-threshold", "threshold setting"),
    ("data-add=\"tasks\"", "CRUD tasks"), ("data-add=\"calendar\"", "CRUD calendar"),
    ("data-add=\"journals\"", "CRUD journals"), ("data-add=\"tb\"", "CRUD tb"),
    ("data-add=\"pnl\"", "CRUD pnl"), ("data-add=\"openItems\"", "CRUD open items"),
    ("data-add=\"evidence\"", "CRUD evidence"),
    ("computeKPIs", "KPI engine"), ("zeroChecks", "zero checks"),
    ("SAMPLE", "SAMPLE marking"),
    ("https://ahmedezzat72.github.io/", "portfolio link"),
    ("https://github.com/ahmedezzat72", "GitHub link"),
    ("AI-assisted", "honest AI-assisted note"),
    ("لا تدّعي ملكية إقفال الشهر بالكامل", "no full-close ownership claim"),
]:
    check(f"html: {label}", token in html)
check("html: no CDN / external script or stylesheet",
      not re.search(r'<script[^>]+src=|<link[^>]+href=', html))
check("html: no external resources at all",
      not re.search(r'(src|href)="https?://(?!ahmedezzat72\.github\.io|github\.com/ahmedezzat72)', html))
check("html: user zoom not disabled", "user-scalable=no" not in html
      and "maximum-scale" not in html)

# ---------------------------------------------------------------- JS in Node
node = shutil.which("node")
if node:
    js = re.search(r"<script>(.*?)</script>", html, re.S).group(1)
    with tempfile.TemporaryDirectory() as td:
        app = Path(td) / "app.js"
        app.write_text(js, encoding="utf-8")
        r = subprocess.run([node, "--check", str(app)], capture_output=True, text=True)
        check("JavaScript syntax (node --check)", r.returncode == 0, r.stderr[:300])
        driver = Path(td) / "driver.js"
        driver.write_text(
            "const m = require('./app.js');\n"
            "const d = JSON.parse(JSON.stringify(m.SEED));\n"
            "const k = m.computeKPIs(d);\n"
            "const z = m.zeroChecks(d, k);\n"
            # live-entry: completing the blocked cash task moves readiness
            "const d2 = JSON.parse(JSON.stringify(m.SEED));\n"
            "d2.tasks.find(t => t.id === 'T05').status = 'مكتملة';\n"
            "const k2 = m.computeKPIs(d2);\n"
            # raising materiality un-flags smaller movements
            "const d3 = JSON.parse(JSON.stringify(m.SEED)); d3.materiality = 60000;\n"
            "const k3 = m.computeKPIs(d3);\n"
            "console.log(JSON.stringify({k, z, r2: k2.readinessPct, b2: k2.blocked,"
            " f3: k3.tbFlagged, pct: m.pctChange(100, 130),"
            " flag: m.isFlagged(100000, 120000, 15, 10000)}));\n",
            encoding="utf-8")
        r = subprocess.run([node, str(driver)], capture_output=True, text=True)
        check("node driver runs", r.returncode == 0, r.stderr[:300])
        if r.returncode == 0:
            out = json.loads(r.stdout)
            k = out["k"]
            check("JS KPIs match expected",
                  abs(k["readinessPct"] - EXP["readiness"]) < 0.05
                  and k["tasksDone"] == EXP["done"] and k["overdue"] == EXP["overdue"]
                  and k["blocked"] == EXP["blocked"] and k["jPosted"] == EXP["posted"]
                  and k["jUnbalanced"] == EXP["unbalanced"]
                  and k["tbUnexplained"] == EXP["tb_unexplained"]
                  and k["pnlUnexplained"] == EXP["pnl_unexplained"]
                  and k["openAmount"] == EXP["open_amount"]
                  and k["evidenceMissing"] == EXP["ev_missing"]
                  and abs(k["calOnTimePct"] - EXP["cal_on_time"]) < 0.05
                  and k["attention"] == EXP["attention"], json.dumps(k))
            check("JS zero checks: first four are zero, unbalanced = 1",
                  all(abs(v) < 0.005 for _, v in out["z"][:4])
                  and out["z"][4][1] == EXP["unbalanced"], str(out["z"]))
            check("JS live-entry: completing blocked task raises readiness",
                  out["r2"] > EXP["readiness"] and out["b2"] == EXP["blocked"] - 1)
            check("JS threshold/materiality sensitivity", out["f3"] < EXP["tb_flagged"]
                  and abs(out["pct"] - 30) < 1e-9 and out["flag"] is True)
else:
    print("  skip node checks (node not available)")

# ---------------------------------------------------------------- CSV round-trip
with open(ROOT / "sample-data.csv", encoding="utf-8") as fh:
    rows = list(csv.DictReader(fh))
check("csv rows = tasks", len(rows) == EXP["tasks"])
check("csv header matches web TASK_FIELDS",
      list(rows[0].keys()) == ["id", "title", "branch", "owner", "category",
                               "dueDay", "status", "weight", "blocker", "evidence"])
check("csv matches web seed tasks",
      all(r["id"] == t["id"] and r["title"] == t["title"] and r["branch"] == t["branch"]
          and int(r["dueDay"]) == t["dueDay"] and r["status"] == t["status"]
          and int(r["weight"]) == t["weight"] for r, t in zip(rows, tasks)))
check("csv readiness reconciles",
      sum(int(r["weight"]) for r in rows if r["status"] == "مكتملة") == EXP["done_w"]
      and sum(int(r["weight"]) for r in rows) == EXP["total_w"])

# ---------------------------------------------------------------- Excel structure
from openpyxl import load_workbook
wb = load_workbook(ROOT / "month-end-reporting-control-tower.xlsx")
check("excel 7 sheets", len(wb.sheetnames) == 7, str(wb.sheetnames))
check("excel sheet names", wb.sheetnames == [
    "شرح واستخدام", "الإعدادات والقوائم", "مهام وتقويم الفروع",
    "قيود وميزان المراجعة", "تباينات وبنود وأدلة", "لوحة المؤشرات", "فحوصات صفرية"],
    str(wb.sheetnames))
check("excel all sheets RTL",
      all(wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
check("excel print A4 + fitToWidth on all sheets",
      all(str(wb[s].page_setup.paperSize) == str(wb[s].PAPERSIZE_A4)
          and wb[s].page_setup.fitToWidth == 1
          and wb[s].sheet_properties.pageSetUpPr.fitToPage for s in wb.sheetnames))
check("excel no external links", len(getattr(wb, "_external_links", [])) == 0)
check("excel no macros (xlsx)", not any(
    n.endswith(".bin") for n in wb.sheetnames))

formulas = [c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=")]
check("excel SUMIFS used", any("SUMIFS" in f for f in formulas))
check("excel COUNTIF(S) used", any("COUNTIF" in f for f in formulas))
check("excel SUMPRODUCT used", any("SUMPRODUCT" in f for f in formulas))
check("excel many guarded spare-row formulas", len(formulas) > 300, str(len(formulas)))
check("excel formulas reference settings (as-of/threshold/materiality)",
      any("الإعدادات والقوائم" in f for f in formulas))

fills = {c.fill.fgColor.rgb for ws in wb.worksheets for row in ws.iter_rows() for c in row
         if c.fill and c.fill.fgColor and c.fill.fgColor.rgb}
check("excel yellow inputs + blue formulas",
      any(str(f).endswith("FFF2CC") for f in fills)
      and any(str(f).endswith("DDEBF7") for f in fills))
check("excel data validations present",
      sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets) >= 8)
check("excel freeze panes on data/dashboard/checks sheets",
      all(wb[s].freeze_panes for s in wb.sheetnames[2:]))

task_ws = wb["مهام وتقويم الفروع"]
check("excel task seed matches web",
      [task_ws.cell(r, 1).value for r in range(4, 22)] == [t["id"] for t in tasks]
      and [task_ws.cell(r, 8).value for r in range(4, 22)] == [t["weight"] for t in tasks])
check("excel spare task row has guarded formulas",
      isinstance(task_ws.cell(43, 11).value, str)
      and task_ws.cell(43, 11).value.startswith("=IF"))
set_ws = wb["الإعدادات والقوائم"]
check("excel settings cells", set_ws["B4"].value == 1 and set_ws["B5"].value == 15
      and set_ws["B6"].value == 10000)

# ---------------------------------------------------------------- LibreOffice recalc
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run(
            [soffice, "--headless", "--norestore", "--convert-to", "xlsx",
             "--outdir", td, str(ROOT / "month-end-reporting-control-tower.xlsx")],
            capture_output=True, text=True, timeout=180)
        converted = Path(td) / "month-end-reporting-control-tower.xlsx"
        check("libreoffice recalc converts", r.returncode == 0 and converted.is_file(),
              (r.stdout + r.stderr)[:300])
        if converted.is_file():
            wb2 = load_workbook(converted, data_only=True)
            dash = wb2["لوحة المؤشرات"]
            vals = {dash.cell(row, 1).value: dash.cell(row, 2).value
                    for row in range(4, 25)}
            check("LO dashboard readiness", abs(vals["نسبة جاهزية التقارير (مرجحة بالأوزان)"]
                  - EXP["readiness"] / 100) < 0.001, str(vals))
            check("LO dashboard tasks", vals["إجمالي المهام"] == EXP["tasks"]
                  and vals["مهام مكتملة"] == EXP["done"]
                  and vals["مهام متأخرة"] == EXP["overdue"]
                  and vals["مهام محظورة"] == EXP["blocked"])
            check("LO dashboard journals", vals["قيود مُرحّلة"] == EXP["posted"]
                  and vals["قيود تمت مراجعتها"] == EXP["reviewed"]
                  and vals["قيود مسودة"] == EXP["draft"]
                  and vals["قيود غير متوازنة"] == EXP["unbalanced"])
            check("LO dashboard tb/pnl", vals["حركات ميزان مُعلَّمة"] == EXP["tb_flagged"]
                  and vals["حركات ميزان بلا تفسير"] == EXP["tb_unexplained"]
                  and vals["تباينات P&L بلا تفسير"] == EXP["pnl_unexplained"])
            check("LO dashboard open/evidence/calendar",
                  vals["قيمة البنود المفتوحة (جنيه)"] == EXP["open_amount"]
                  and vals["بنود مفتوحة متأخرة"] == EXP["open_overdue"]
                  and vals["أدلة ناقصة"] == EXP["ev_missing"]
                  and abs(vals["تقارير فروع في الموعد %"] - EXP["cal_on_time"] / 100) < 0.001)
            chk = wb2["فحوصات صفرية"]
            check("LO zero checks first four = 0",
                  all(abs((chk.cell(row, 2).value or 0)) < 0.005 for row in range(4, 8)),
                  str([chk.cell(row, 2).value for row in range(4, 12)]))
            check("LO quality alerts match expected",
                  chk.cell(8, 2).value == EXP["unbalanced"]
                  and chk.cell(9, 2).value == 0
                  and chk.cell(10, 2).value == EXP["tb_unexplained"]
                  and chk.cell(11, 2).value == EXP["pnl_unexplained"])
            errors = [f"{ws.title}!{c.coordinate}={c.value}"
                      for ws in wb2.worksheets for row in ws.iter_rows() for c in row
                      if isinstance(c.value, str) and c.value.startswith("#")]
            check("LO no formula errors anywhere", not errors, "; ".join(errors[:5]))
else:
    print("  skip LibreOffice recalc (not available)")

# ---------------------------------------------------------------- README / preview
for token, label in [
    ("https://ahmedezzat72.github.io/month-end-reporting-control-tower/", "homepage placeholder"),
    ("https://ahmedezzat72.github.io/", "portfolio link"),
    ("https://github.com/ahmedezzat72", "GitHub link"),
    ("Ahmed Ezzat Ahmed", "author"),
    ("month-end", "topics"), ("trial-balance", "topics 2"),
    (f"{EXP['readiness']}%", "seed readiness in README"),
    (f"{EXP['open_amount']:,}", "seed open amount in README"),
    ("SAMPLE", "SAMPLE in README"), ("English summary", "English summary"),
    ("لا يدّعي ملكية إقفال الشهر بالكامل", "honest scope in README"),
    ("Cairo & Remote", "location"),
]:
    check(f"readme: {label}", token in readme)
for token in [f"{EXP['readiness']}%", str(EXP["attention"]), "SAMPLE", "Illustration"]:
    check(f"preview contains {token}", token in preview)
check("preview is 1200x630 svg", 'width="1200"' in preview and 'height="630"' in preview)

# ---------------------------------------------------------------- forbidden claims
FORBIDDEN = [
    "POS", "Odoo", "SAP", "QuickBooks", "Xero", "Power BI", "PowerBI", "IFRS",
    "tax filing", "file taxes", "تقديم الإقرار", "إقرار ضريبي",
    "full month-end close ownership", "أملك إقفال الشهر", "مسؤول عن الإقفال الكامل",
    "salary", "مرتب", "راتب شهري", "Shebin", "شبين القناطر",
    "Ampersand", "Dumbo", "ODAK", "Data Link",
]
texts = {"index.html": html, "README.md": readme, "preview.svg": preview,
         "build_workbook.py": builder,
         "sample-data.csv": (ROOT / "sample-data.csv").read_text(encoding="utf-8")}
for name, text in texts.items():
    # word-boundary scan so e.g. "position" / "المرتبطة" / "SAMPLE" do not
    # false-positive on POS / مرتب / SAP
    hits = [w for w in FORBIDDEN if re.search(
        r"(?<![A-Za-z0-9_؀-ۿ])" + re.escape(w) + r"(?![A-Za-z0-9_؀-ۿ])",
        text, re.I)]
    check(f"forbidden-claims scan clean: {name}", not hits, ", ".join(hits))

print(f"\n{CHECKS - len(FAILURES)}/{CHECKS} checks passed")
if FAILURES:
    print("FAILED:", ", ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")
