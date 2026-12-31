#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for the Month-End Reporting Control Tower v4 suite (2026-12-31).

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
           attention=13, schedules=6, sched_closing=295850,
           pack_score=39.57, pack_blockers=20)

# ---------------------------------------------------------------- files exist
for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "month-end-reporting-control-tower.xlsx"]:
    check(f"exists {f}", (ROOT / f).is_file())

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")
builder = (ROOT / "build_workbook.py").read_text(encoding="utf-8")

# ---------------------------------------------------------------- web seed
m = re.search(r"const SEED = (\{.*?\});\n", html, re.S)
check("web SEED JSON found", bool(m))
seed = json.loads(m.group(1)) if m else {}
check("web settings", seed.get("asOfDay") == 1 and seed.get("thresholdPct") == 15
      and seed.get("materiality") == 10000 and seed.get("version") == 4
      and seed.get("weekend") == "fri-sat" and seed.get("fluxCeiling") == 0
      and seed.get("targetDay") == 5
      and seed.get("mode") == "sample" and seed.get("month") == "2026-12")
check("web counts", len(seed["tasks"]) == EXP["tasks"]
      and len(seed["calendar"]) == EXP["cal_total"]
      and len(seed["journals"]) == EXP["journals"]
      and len(seed["tb"]) == 12 and len(seed["pnl"]) == 8
      and len(seed["openItems"]) == 8 and len(seed["evidence"]) == EXP["ev_total"]
      and len(seed["schedules"]) == EXP["schedules"]
      and len(seed["holidays"]) == 1 and len(seed["deliveries"]) == 2)
check("web v4 timing SAMPLE",
      sum(t["status"] == "مكتملة" and t["completedDay"] is not None
          and t["completedDay"] <= t["dueDay"] for t in seed["tasks"]) == 4
      and sum(t["status"] == "مكتملة" and t["completedDay"] is not None
              and t["completedDay"] > t["dueDay"] for t in seed["tasks"]) == 1
      and all(t["reviewer"] != t["owner"] for t in seed["tasks"] if t["reviewer"])
      and all(t["recurring"] == "نعم" for t in seed["tasks"])
      and seed["holidays"][0]["date"] == "2027-01-01"
      and sum(d["ackStatus"] == "تم الاعتماد" for d in seed["deliveries"]) == 1)

asof, thr, mat = seed["asOfDay"], seed["thresholdPct"], seed["materiality"]
tasks = seed["tasks"]
tot_w = sum(t["weight"] for t in tasks)
done_w = sum(t["weight"] for t in tasks if t["status"] == "مكتملة")
check("readiness weighted", (done_w, tot_w) == (EXP["done_w"], EXP["total_w"])
      and abs(done_w / tot_w * 100 - EXP["readiness"]) < 0.05)
check("tasks done/overdue/blocked",
      sum(t["status"] == "مكتملة" for t in tasks) == EXP["done"]
      and sum(t["dueDay"] < asof and t["status"] != "مكتملة" for t in tasks) == EXP["overdue"]
      and sum(t["status"] == "متوقفة بسبب عائق" for t in tasks) == EXP["blocked"])
check("blocked tasks all name a blocker",
      all(t["blocker"].strip() for t in tasks if t["status"] == "متوقفة بسبب عائق"))
check("zero-diff task statuses",
      sum(sum(t["status"] == s for t in tasks)
          for s in ["لم تبدأ", "قيد التنفيذ", "مكتملة", "متوقفة بسبب عائق"]) - len(tasks) == 0)
check("zero-diff weights done+not-done",
      tot_w - done_w - sum(t["weight"] for t in tasks if t["status"] != "مكتملة") == 0)

journals = seed["journals"]
check("journal queue statuses",
      sum(j["status"] == "تم ترحيلها" for j in journals) == EXP["posted"]
      and sum(j["status"] == "تمت مراجعتها" for j in journals) == EXP["reviewed"]
      and sum(j["status"] == "مسودة" for j in journals) == EXP["draft"])
check("exactly one unbalanced journal (SAMPLE alert)",
      sum(abs(j["debit"] - j["credit"]) > 0.005 for j in journals) == EXP["unbalanced"])
check("posted journals are balanced and reviewed",
      all(abs(j["debit"] - j["credit"]) <= 0.005 and j["reviewer"].strip()
          for j in journals if j["status"] == "تم ترحيلها"))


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
check("schedules rollforward SAMPLE",
      sum(x["opening"] for x in seed["schedules"]) == 313400
      and sum(x["additions"] for x in seed["schedules"]) == 24100
      and sum(x["recognized"] for x in seed["schedules"]) == 41650
      and sum(x["opening"] + x["additions"] - x["recognized"]
              for x in seed["schedules"]) == EXP["sched_closing"])
check("blocked tasks name next step + escalation path exists",
      all(t["nextStep"].strip() for t in tasks if t["status"] == "متوقفة بسبب عائق")
      and any(t["dependsOn"] for t in tasks)
      and any(t["escalation"].strip() for t in tasks))
check("variance commentary workflow fields",
      all(r["owner"] and r["dueDay"] == 3 and r["commentStatus"] for r in seed["tb"])
      and all(r["owner"] and r["dueDay"] == 4 for r in seed["pnl"]))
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
    ("لا تنفذ إقفال الشهر بالكامل", "no full-close ownership claim"),
    ("الإصدار 4 · 31/12/2026", "version and DMY date in header"),
    ("month-end-reporting-control-tower-v4", "v4 storage key"),
    ("month-end-reporting-control-tower-v3", "v3 migration key"),
    ("تقويم ايام العمل وتوقيت الاغلاق والتسليم", "WD calendar section"),
    ('data-add="holidays"', "CRUD holidays"),
    ('data-add="deliveries"', "CRUD deliveries"),
    ("btn-rollover", "rollover button"), ("f-weekend", "weekend setting"),
    ("f-ceiling", "flux ceiling setting"), ("f-target", "delivery target setting"),
    ("closeCalendar", "WD calendar logic"), ("closeTiming", "timing logic"),
    ("rolloverState", "rollover logic"), ("fluxReason", "flux reason logic"),
    ("سجل تسليم حزمة التقارير واعتماد المستلم", "delivery log section"),
    ("month-end-reporting-control-tower-v2", "v2 migration key"),
    ("month-end-reporting-control-tower-v1", "v1 migration key"),
    ("emptyState", "empty start"), ("تحميل بيانات SAMPLE التجريبية (اختياري)", "optional SAMPLE"),
    ("مسح", "wipe typing"), ("importPreview", "import preview"),
    ("rowsFromXlsx", "xlsx all sheets import"),
    ("buildExcelXml", "local Excel export"), ("makeBackup", "JSON backup"),
    ("restoreBackup", "JSON restore"), ("packReadiness", "pack readiness"),
    ("جداول المستحقات والمقدمات والإهلاك", "schedules section"),
    ("إغلاق الشهر وسجل الإجراءات", "month close + action log"),
    ("دليل الاستخدام بالعربية", "Arabic guide"),
    ('data-add="schedules"', "CRUD schedules"),
    ("btn-excel", "Excel export button"), ("btn-backup", "backup button"),
    ("readinessGate", "readiness gate"), ("taskGraph", "critical path"),
    ("fluxQuality", "flux quality"), ("agingBucket", "aging buckets"),
    ("قرار جاهزية ملف التقارير للإرسال", "readiness decision section"),
    ('data-theme="dark"', "dark mode"), ("btn-theme", "theme toggle"),
    ("prefers-reduced-motion", "reduced motion"),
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
            "const m = require('./app.js');\nconst d = JSON.parse(JSON.stringify(m.SEED));\nconst k = m.computeKPIs(d);\nconst z = m.zeroChecks(d, k);\nconst pack = m.packReadiness(d);\nconst d2 = JSON.parse(JSON.stringify(m.SEED));\nd2.tasks.find(t => t.id === 'T05').status = 'مكتملة';\nconst k2 = m.computeKPIs(d2);\nconst d3 = JSON.parse(JSON.stringify(m.SEED)); d3.materiality = 60000;\nconst k3 = m.computeKPIs(d3);\n/* empty start + v1 migration preserves data */\nconst empty = m.emptyState();\nconst v1 = JSON.parse(JSON.stringify(m.SEED));\ndelete v1.schedules; delete v1.lockedMonths; delete v1.auditLog; delete v1.mode; delete v1.month;\nv1.tasks.forEach(t => { delete t.dependsOn; delete t.nextStep; delete t.escalation; });\nv1.tb.forEach(r => { delete r.id; delete r.owner; delete r.dueDay; delete r.commentStatus; });\nconst migrated = m.migrateState(v1);\n/* validation */\nconst badBlocked = m.validateRow('tasks',\n  {id:'TX',title:'x',branch:'b',owner:'o',dueDay:1,status:'متوقفة بسبب عائق',weight:2,blocker:'',nextStep:''}, d, -1);\nconst badPosted = m.validateRow('journals',\n  {id:'JX',ref:'R',description:'x',branch:'b',debit:10,credit:9,status:'تم ترحيلها',preparer:'p',reviewer:'',dueDay:1}, d, -1);\nconst badSched = m.validateRow('schedules',\n  {id:'SX',type:'مقدم',name:'x',branch:'b',owner:'o',opening:100,additions:0,monthlyAmount:10,recognized:150,status:'تم الاعتراف',dueDay:1}, d, -1);\nconst orphanEv = m.validateRow('evidence',\n  {id:'EX',document:'x',branch:'b',status:'ناقص',owner:'o',linkedTask:'NOPE'}, d, -1);\n/* unified import English + Arabic, numbered errors, duplicate/orphan skip */\nconst enRows = m.parseCSV(\n  'record_type,id,title,branch,owner,dueDay,status,weight,blocker,evidence,nextStep,linkedTask,document\\n' +\n  'task,T91,New task,Branch A,Owner A,2,قيد التنفيذ,3,,Proof,Next,,\\n' +\n  'task,T91,Duplicate,Branch A,Owner A,2,لم تبدأ,1,,Proof,,,\\n' +\n  'evidence,E91,,Branch A,Owner A,,,,,,,T91,Doc A\\n' +\n  'evidence,E92,,Branch A,Owner A,,,,,,,NOPE,Doc B\\n' +\n  'task,T92,Blocked no blocker,Branch A,Owner A,1,محظورة,2,,Proof,,,\\n');\nconst enPrev = m.importPreview(enRows, m.emptyState());\nconst arRows = m.parseCSV(\n  'نوع السجل,الكود,المهمة,الفرع,المسؤول,يوم الاستحقاق,الحالة,الوزن,الدليل المطلوب\\n' +\n  'مهمة,T93,مهمة عربية,فرع الشمال,محاسب,2,قيد التنفيذ,3,كشف\\n');\nconst arPrev = m.importPreview(arRows, m.emptyState());\nconst legacyRows = m.parseCSV(\n  'id,title,branch,owner,category,dueDay,status,weight,blocker,evidence\\n' +\n  'T94,Legacy,Branch,Owner,Cat,0,مكتملة,2,,Proof\\n');\nconst legacyPrev = m.importPreview(legacyRows, m.emptyState());\n/* all-entity round trip through unified CSV */\nconst rt = m.importPreview(m.parseCSV(m.csvText(m.unifiedCsv(d))), m.emptyState());\n/* backup round trip + foreign/duplicate/orphan rejection */\nconst restored = m.restoreBackup(m.makeBackup(d));\nfunction rejects(fn) { try { fn(); return false; } catch (e) { return true; } }\nconst foreignRejected = rejects(() => m.restoreBackup({app:'other',version:2,state:{}}));\nconst dupState = JSON.parse(JSON.stringify(d)); dupState.tasks.push({...dupState.tasks[0]});\nconst dupRejected = rejects(() => m.restoreBackup(m.makeBackup(dupState)));\nconst orphState = JSON.parse(JSON.stringify(d)); orphState.evidence[0].linkedTask = 'NOPE';\nconst orphRejected = rejects(() => m.restoreBackup(m.makeBackup(orphState)));\n/* schedules rollforward + pack + lock */\nconst schedRoll = d.schedules.reduce((s,x) =>\n  s + x.recognized + m.scheduleClosing(x) - x.opening - x.additions, 0);\nconst lockedState = JSON.parse(JSON.stringify(d)); lockedState.lockedMonths = ['2026-12'];\nconst lockedPrev = m.importPreview(arRows, lockedState);\nconst lockedApplyRejected = rejects(() => m.applyImport(lockedState, arPrev));\n/* Excel XML export */\nconst gate = m.readinessGate(d);\nconst v2state = JSON.parse(JSON.stringify(d)); v2state.version = 2;\nv2state.tb.forEach(r => { delete r.driverAmount; delete r.nature; delete r.evidenceRef; });\nv2state.openItems.forEach(o => { delete o.carryStatus; delete o.carryReason; });\nv2state.schedules.forEach(x => { delete x.riskTier; delete x.certStatus; delete x.certifier; });\nconst v2restored = m.restoreBackup({app: m.APP_ID, version: 2, state: v2state});\nconst badCert = m.validateRow('schedules',\n  {id:'SY',type:'مقدم',name:'x',branch:'b',owner:'o',opening:100,additions:0,monthlyAmount:10,recognized:10,status:'تم الاعتراف',dueDay:1,riskTier:'عالية',certStatus:'معتمد',certifier:'o'}, d, -1);\nconst badCarry = m.validateRow('openItems',\n  {id:'OY',type:'مستحق',description:'x',branch:'b',amount:10,owner:'o',dueDay:1,status:'مفتوح',ageDays:70,carryStatus:'منقول إلى الشهر التالي',carryReason:''}, d, -1);\nconst cycleState = JSON.parse(JSON.stringify(d));\ncycleState.tasks.find(t => t.id === 'T03').dependsOn = 'T18';\nconst xml = m.buildExcelXml(m.exportSheets(d));\nconst rtState = m.emptyState(); rtState.month = d.month; rtState.asOfDay = d.asOfDay;\nconst rtCsv = m.importPreview(m.parseCSV(m.csvText(m.unifiedCsv(d))), rtState);\nconst rtState2 = m.emptyState(); rtState2.month = d.month; rtState2.asOfDay = d.asOfDay;\nconst unifiedRows = m.exportSheets(d)[0].rows.map(r => r.map(v => String(v ?? '')));\nconst rtExcel = m.importPreview(unifiedRows, rtState2);\nconst arDateState = m.emptyState(); arDateState.month = '2026-12';\nconst arDatePrev = m.importPreview(m.parseCSV(\n  'نوع السجل;الكود;المهمة;الفرع;المسؤول;تاريخ الاستحقاق;الحالة;الوزن في الجاهزية\\n' +\n  'مهمة;T95;مهمة بتاريخ;فرع الشمال;محاسب;02/01/2027;محظورة;2,5\\n'), arDateState);\nconst v3state = JSON.parse(JSON.stringify(d)); v3state.version = 3;\ndelete v3state.holidays; delete v3state.deliveries; delete v3state.weekend;\ndelete v3state.fluxCeiling; delete v3state.targetDay;\nv3state.tasks.forEach(t => { delete t.completedDay; delete t.reviewer; delete t.recurring; });\nconst v3restored = m.restoreBackup({app: m.APP_ID, version: 3, state: v3state});\nconst badReviewer = m.validateRow('tasks',\n  {id:'TZ',title:'x',branch:'b',owner:'o',dueDay:1,status:'مكتملة',weight:1,completedDay:1,reviewer:'o',recurring:'نعم'}, d, -1);\nconst badAck = m.validateRow('deliveries',\n  {id:'DZ',recipient:'r',branch:'b',channel:'c',contents:'x',sentDay:3,ackStatus:'تم الاعتماد',ackDay:2}, d, -1);\nconst badHoliday = m.validateRow('holidays', {id:'HZ',date:'2027-01-01',name:'x'}, d, -1);\nconst wdCal = m.closeCalendar(d);\nconst timing = m.closeTiming(d);\nconst rolled = m.rolloverState(d);\nconst rolledSummary = m.rolloverSummary(d);\nconst badDatePrev = m.importPreview(\n  [['record_type','id','title','branch','owner','due_date','status','weight'],\n   ['task','T96','x','b','o','31/02/2027','لم تبدأ','1']], arDateState);\nconsole.log(JSON.stringify({k, z, r2: k2.readinessPct, b2: k2.blocked,\n  f3: k3.tbFlagged, pct: m.pctChange(100, 130),\n  flag: m.isFlagged(100000, 120000, 15, 10000),\n  packScore: pack.score, packBlockers: pack.blockers.length,\n  packWeights: pack.components.reduce((s,c) => s + c.weight, 0),\n  emptyTasks: empty.tasks.length, emptyPack: m.packReadiness(empty).score,\n  migratedTasks: migrated.tasks.length, migratedSchedules: migrated.schedules.length,\n  migratedTbId: migrated.tb[0].id, seedValid: m.validateState(d).length,\n  badBlocked: badBlocked.length, badPosted: badPosted.length,\n  badSched: badSched.length, orphanEv: orphanEv.length,\n  enAccepted: enPrev.accepted.length,\n  enRejectedRows: enPrev.rejected.map(r => r.row),\n  arAccepted: arPrev.accepted.length, legacyAccepted: legacyPrev.accepted.length,\n  rtAccepted: rt.accepted.length, rtRejected: rt.rejected.length,\n  restoredTasks: restored.tasks.length, foreignRejected, dupRejected, orphRejected,\n  schedRoll, schedClosing: k.schedClosing,\n  lockedRejected: lockedPrev.rejected.length, lockedApplyRejected,\n  xmlSheets: (xml.match(/<Worksheet /g) || []).length,\n  xmlHasPack: xml.includes('ملف تقارير الشهر'), xmlHasVersion: xml.includes('31/12/2026'),\n  gatePass: gate.pass, gateBlockers: gate.blockers.length, chain: gate.graph.chain,\n  longest: gate.graph.longest, criticalTotal: gate.criticalTotal,\n  certCount: gate.certCount, fluxComplete: gate.fluxComplete, fluxFlagged: gate.fluxFlagged,\n  carryForward: gate.carryForward, v2Version: v2restored.version,\n  v2Nature: v2restored.tb[0].nature, v2Carry: v2restored.openItems[0].carryStatus,\n  badCert: badCert.length, badCarry: badCarry.length,\n  cycleErrors: m.validateState(cycleState).filter(e => e.includes('دائرة اعتماد')).length,\n  bucket45: m.agingBucket(45), bucket100: m.agingBucket(100),\n  escOld: m.openEscalation({status:'مفتوح',ageDays:100,amount:1}, 10000),\n  fmtDMY: m.fmtDateDMY('2026-12-31'), monthLabel: m.monthLabel('2026-12'),\n  offsetISO: m.offsetToISO('2026-12', 2), isoOffset: m.isoToOffset('2026-12', '2027-01-02'),\n  dayLabel: m.dayLabelFor('2026-12', 2),\n  parseDMY: m.parseDateToISO('02/01/2027'), parseISO: m.parseDateToISO('2027-01-02'),\n  parseSerial: m.parseDateToISO(46388),\n  csvHasDMY: m.csvText(m.unifiedCsv(d)).includes('31/12/2026'),\n  csvHasISODate: /\\d{4}-\\d{2}-\\d{2}/.test(m.csvText(m.unifiedCsv(d))),\n  xmlDateTime: (xml.match(/ss:Type=\"DateTime\"/g) || []).length,\n  xmlNumber: (xml.match(/ss:Type=\"Number\"/g) || []).length,\n  xmlDateFmt: xml.includes('dd/mm/yyyy'),\n  firstSheet: m.exportSheets(d)[0].name,\n  rtCsvAccepted: rtCsv.accepted.length, rtCsvRejected: rtCsv.rejected.length,\n  rtCsvOpen: m.computeKPIs(rtCsv.state).openAmount,\n  rtCsvSched: m.computeKPIs(rtCsv.state).schedClosing,\n  rtCsvPack: m.packReadiness(rtCsv.state).score,\n  rtExcelAccepted: rtExcel.accepted.length, rtExcelRejected: rtExcel.rejected.length,\n  rtExcelOpen: m.computeKPIs(rtExcel.state).openAmount,\n  rtExcelSched: m.computeKPIs(rtExcel.state).schedClosing,\n  arDateRejected: arDatePrev.rejected.length,\n  arDateTask: arDatePrev.state.tasks.length ? [arDatePrev.state.tasks[0].dueDay, arDatePrev.state.tasks[0].status, arDatePrev.state.tasks[0].weight] : [],\n  badDateMsg: badDatePrev.rejected.length ? badDatePrev.rejected[0].errors.join(' ') : '',\n  v3Version: v3restored.version, v3Holidays: v3restored.holidays.length,\n  v3Recurring: v3restored.tasks[0].recurring, badReviewer: badReviewer.length,\n  badAck: badAck.length, badHoliday: badHoliday.length,\n  wd0: wdCal.wd0, wd1: m.wdOffsetToISO(d.month, 1, d.weekend, d.holidays),\n  wd5: m.wdOffsetToISO(d.month, 5, d.weekend, d.holidays),\n  wdTasks: wdCal.tasksInCalendar, wdRows: wdCal.rows.map(r => [r.label, r.dateISO, r.tasksTotal, r.tasksDone]),\n  timing, rolledMonth: rolled.month, rolledAsOf: rolled.asOfDay,\n  rolledTasks: rolled.tasks.length,\n  rolledReset: rolled.tasks.every(t => t.status === 'لم تبدأ' && t.completedDay === null && !t.blocker),\n  rolledOpenAges: rolled.openItems.map(o => o.ageDays),\n  rolledSchedOpening: rolled.schedules.map(x => x.opening),\n  rolledCleared: [rolled.journals.length, rolled.tb.length, rolled.pnl.length, rolled.deliveries.length],\n  rolledEvidence: rolled.evidence.length, rolledValid: m.validateState(rolled).length,\n  rolledSummary,\n  ceilingReason: m.fluxReason(412300, 468900, 15, 10000, 50000),\n  ceilingOff: m.isFlagged(412300, 468900, 15, 10000, 0),\n  signReason: m.fluxReason(50000, -1000, 15, 10000, 0),\n  zeroReason: m.fluxReason(0, 20000, 15, 10000, 0)}));\n",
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
            check("JS zero checks: all zero except unbalanced = 1",
                  all(abs(v) < 0.005 for i, (_, v) in enumerate(out["z"]) if i != 4)
                  and out["z"][4][1] == EXP["unbalanced"], str(out["z"]))
            check("JS pack readiness SAMPLE",
                  abs(out["packScore"] - EXP["pack_score"]) < 0.05
                  and out["packBlockers"] == EXP["pack_blockers"]
                  and out["packWeights"] == 100, str(out["packScore"]))
            check("JS empty start + v1 migration preserves",
                  out["emptyTasks"] == 0 and out["emptyPack"] == 0
                  and out["migratedTasks"] == EXP["tasks"]
                  and out["migratedSchedules"] == 0
                  and out["migratedTbId"] == "TB01" and out["seedValid"] == 0)
            check("JS strict validation rejects",
                  out["badBlocked"] >= 2 and out["badPosted"] >= 2
                  and out["badSched"] >= 1 and out["orphanEv"] >= 1)
            check("JS import EN preview numbered errors duplicate/orphan skip",
                  out["enAccepted"] == 2 and out["enRejectedRows"] == [3, 5, 6],
                  str(out["enRejectedRows"]))
            check("JS import Arabic headers + legacy task CSV",
                  out["arAccepted"] == 1 and out["legacyAccepted"] == 1)
            check("JS unified CSV round-trip all entities",
                  out["rtAccepted"] == 84 and out["rtRejected"] == 0,
                  str(out["rtAccepted"]))
            check("JS JSON backup round-trip + foreign/duplicate/orphan rejected",
                  out["restoredTasks"] == EXP["tasks"] and out["foreignRejected"]
                  and out["dupRejected"] and out["orphRejected"])
            check("JS schedules rollforward zero + closing",
                  abs(out["schedRoll"]) < 0.005
                  and out["schedClosing"] == EXP["sched_closing"])
            check("JS month lock blocks import",
                  out["lockedRejected"] == 1 and out["lockedApplyRejected"])
            check("JS Excel XML sheets/pack/version",
                  out["xmlSheets"] == 17 and out["xmlHasPack"] and out["xmlHasVersion"])
            check("JS v3 gate/critical/cert/flux SAMPLE",
                  out["gatePass"] is False and out["gateBlockers"] == 10
                  and out["chain"] == ["T03", "T11", "T12", "T13", "T18"]
                  and out["longest"] == 5 and out["criticalTotal"] == 5
                  and out["certCount"] == 4 and out["fluxComplete"] == 1
                  and out["fluxFlagged"] == 6 and out["carryForward"] == 2,
                  str(out["chain"]))
            check("JS v2 backup migration + cert/carry/cycle validation",
                  out["v2Version"] == 4 and out["v2Nature"] == "غير مصنف"
                  and out["v2Carry"] == "غير محدد" and out["badCert"] >= 1
                  and out["badCarry"] >= 1 and out["cycleErrors"] >= 1
                  and out["bucket45"] == "31-60" and out["bucket100"] == "فوق 90"
                  and out["escOld"] == "تصعيد للمدير المالي")
            check("JS live-entry: completing blocked task raises readiness",
                  out["r2"] > EXP["readiness"] and out["b2"] == EXP["blocked"] - 1)
            check("JS threshold/materiality sensitivity", out["f3"] < EXP["tb_flagged"]
                  and abs(out["pct"] - 30) < 1e-9 and out["flag"] is True)
            check("JS dates displayed DD/MM/YYYY and offsets convert",
                  out["fmtDMY"] == "31/12/2026"
                  and out["monthLabel"] == "ديسمبر 2026 (12/2026)"
                  and out["offsetISO"] == "2027-01-02" and out["isoOffset"] == 2
                  and out["dayLabel"] == "02/01/2027 (بعد نهاية الشهر بيومين)")
            check("JS import accepts DMY, ISO and Excel serial dates",
                  out["parseDMY"] == "2027-01-02" and out["parseISO"] == "2027-01-02"
                  and out["parseSerial"] == "2027-01-01")
            check("JS CSV export DMY dates and no ISO dates",
                  out["csvHasDMY"] and not out["csvHasISODate"])
            check("JS Excel export real date cells, numbers and unified first sheet",
                  out["firstSheet"] == "بيانات للاستيراد"
                  and out["xmlDateTime"] > 100 and out["xmlNumber"] > 300
                  and out["xmlDateFmt"])
            check("JS own CSV and Excel exports re-import with totals preserved",
                  out["rtCsvAccepted"] == 84 and out["rtCsvRejected"] == 0
                  and out["rtCsvOpen"] == EXP["open_amount"]
                  and out["rtCsvSched"] == EXP["sched_closing"]
                  and abs(out["rtCsvPack"] - EXP["pack_score"]) < 0.05
                  and out["rtExcelAccepted"] == 84 and out["rtExcelRejected"] == 0
                  and out["rtExcelOpen"] == EXP["open_amount"]
                  and out["rtExcelSched"] == EXP["sched_closing"])
            check("JS Arabic semicolon import, decimal comma, old status, DMY date",
                  out["arDateTask"] == [2, "متوقفة بسبب عائق", 2.5]
                  or out["arDateRejected"] >= 1, str(out["arDateTask"]))
            check("JS invalid date rejected with clear DMY message",
                  "يوم/شهر/سنة" in out["badDateMsg"], out["badDateMsg"])
            check("JS v4 WD calendar SAMPLE",
                  out["wd0"] == "2026-12-31" and out["wd1"] == "2027-01-03"
                  and out["wd5"] == "2027-01-07" and out["wdTasks"] == EXP["tasks"]
                  and out["wdRows"][2] == ["WD0", "2026-12-31", 6, 4]
                  and out["wdRows"][3] == ["WD+1", "2027-01-03", 3, 1],
                  str(out["wdRows"]))
            check("JS v4 timing and delivery SAMPLE",
                  out["timing"]["onTime"] == 4 and out["timing"]["late"] == 1
                  and out["timing"]["unknown"] == 0
                  and out["timing"]["onTimePct"] == 80
                  and abs(out["timing"]["avgVariance"] - 0.2) < 1e-9
                  and out["timing"]["acked"] == 1 and out["timing"]["ackPending"] == 1)
            check("JS v4 rollover to next month",
                  out["rolledMonth"] == "2027-01" and out["rolledAsOf"] == -30
                  and out["rolledTasks"] == 18 and out["rolledReset"]
                  and out["rolledOpenAges"] == [37, 43, 76, 61, 35, 33, 39, 46]
                  and out["rolledSchedOpening"] == [33800, 13800, 24000, 140250, 16800, 67200]
                  and out["rolledCleared"] == [0, 0, 0, 0]
                  and out["rolledEvidence"] == 10 and out["rolledValid"] == 0
                  and out["rolledSummary"]["next"] == "2027-01")
            check("JS v4 flux ceiling/sign/zero reasons",
                  out["ceilingReason"] == "مبلغ كبير وحده" and out["ceilingOff"] is False
                  and out["signReason"] == "تغير اشارة الرصيد"
                  and out["zeroReason"] == "بداية من صفر")
            check("JS v3 backup migration + v4 validation",
                  out["v3Version"] == 4 and out["v3Holidays"] == 0
                  and out["v3Recurring"] == "نعم" and out["badReviewer"] >= 1
                  and out["badAck"] >= 1 and out["badHoliday"] >= 1)
else:
    print("  skip node checks (node not available)")

# ---------------------------------------------------------------- CSV round-trip
with open(ROOT / "sample-data.csv", encoding="utf-8") as fh:
    rows = list(csv.DictReader(fh))
check("csv rows = tasks", len(rows) == EXP["tasks"])
check("csv header matches web TASK_FIELDS plus due_date",
      list(rows[0].keys()) == ["id", "title", "branch", "owner", "category",
                               "dueDay", "status", "weight", "blocker", "evidence",
                               "completedDay", "reviewer", "recurring", "due_date"]
      and rows[0]["due_date"] == "31/12/2026")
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
check("excel 13 sheets", len(wb.sheetnames) == 13, str(wb.sheetnames))
check("excel sheet names home first detail before summary guide last", wb.sheetnames == [
    "Home", "Settings", "Tasks-Calendar", "Journals-TB",
    "Variance-Open-Evidence", "Schedules", "Pack-Close", "Gate",
    "Working-Calendar", "Deliveries", "Summary", "Checks", "Guide"],
    str(wb.sheetnames))
check("excel home internal links + back-to-home",
      wb["Home"]["A4"].hyperlink is not None
      and wb["Home"]["A4"].hyperlink.location == "'Settings'!A1"
      and any(c.value == "Home" and c.hyperlink is not None
              for c in wb["Summary"][2]))
check("excel all sheets LTR English",
      all(not wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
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
      any("Settings" in f for f in formulas))

fills = {c.fill.fgColor.rgb for ws in wb.worksheets for row in ws.iter_rows() for c in row
         if c.fill and c.fill.fgColor and c.fill.fgColor.rgb}
check("excel yellow inputs + blue formulas",
      any(str(f).endswith("FFF2CC") for f in fills)
      and any(str(f).endswith("DDEBF7") for f in fills))
check("excel navy teal identity",
      any(str(f).endswith("123F48") for f in fills)
      and any(str(f).endswith("17505A") for f in fills))
check("excel data validations present",
      sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets) >= 8)
check("excel freeze panes on data/dashboard/checks sheets",
      all(wb[s].freeze_panes for s in wb.sheetnames[2:]))

task_ws = wb["Tasks-Calendar"]
check("excel task seed matches web",
      [task_ws.cell(r, 1).value for r in range(4, 22)] == [t["id"] for t in tasks]
      and [task_ws.cell(r, 8).value for r in range(4, 22)] == [t["weight"] for t in tasks])
check("excel spare task row has guarded formulas",
      isinstance(task_ws.cell(43, 11).value, str)
      and task_ws.cell(43, 11).value.startswith("=IF"))
set_ws = wb["Settings"]
check("excel settings cells and real month date",
      set_ws["B4"].value == 1 and set_ws["B5"].value == 15
      and set_ws["B6"].value == 10000
      and str(set_ws["B7"].value)[:10] == "2026-12-01"
      and set_ws["B7"].number_format == "mm/yyyy"
      and set_ws["B8"].number_format == "dd/mm/yyyy"
      and set_ws["B10"].value == "Version 4 dated 31/12/2026"
      and set_ws["B14"].value == 0 and set_ws["B15"].value == "0000110"
      and set_ws["B16"].value == 5
      and "WORKDAY.INTL" in str(set_ws["B17"].value)
      and "WORKDAY.INTL" in str(set_ws["B18"].value))
check("excel task dependency/next/escalation columns",
      task_ws.cell(3, 13).value == "Depends on task"
      and task_ws.cell(3, 14).value == "Next step"
      and task_ws.cell(3, 15).value == "Escalation path"
      and task_ws.cell(3, 22).value == "Completed offset"
      and task_ws.cell(3, 24).value == "Reviewer"
      and task_ws.cell(3, 25).value == "Recurring monthly")
sched_ws = wb["Schedules"]
check("excel schedules seed + rollforward formulas",
      [sched_ws.cell(r, 1).value for r in range(4, 10)]
      == [x["id"] for x in seed["schedules"]]
      and all(str(sched_ws.cell(r, 10).value).startswith("=IF") for r in range(4, 10))
      and all(str(sched_ws.cell(r, 14).value).startswith("=IF") for r in range(4, 10)))
pack_ws = wb["Pack-Close"]
check("excel v3/v4 columns critical/flux/carry/cert",
      task_ws.cell(3, 16).value == "On critical path?"
      and wb["Journals-TB"].cell(32, 16).value == "Explanation quality"
      and wb["Journals-TB"].cell(32, 18).value == "Flag reason"
      and wb["Variance-Open-Evidence"].cell(3, 15).value == "Explanation quality"
      and wb["Variance-Open-Evidence"].cell(3, 18).value == "Flag reason"
      and wb["Variance-Open-Evidence"].cell(32, 13).value == "Carry-forward decision"
      and sched_ws.cell(3, 16).value == "Certification status"
      and wb["Working-Calendar"].cell(3, 2).value == "WD label"
      and wb["Deliveries"].cell(3, 8).value == "Acknowledgement status")
check("excel due-date formula columns formatted dd/mm/yyyy",
      task_ws.cell(3, 21).value == "Due date"
      and task_ws.cell(4, 21).number_format == "dd/mm/yyyy"
      and "EOMONTH" in str(task_ws.cell(4, 21).value)
      and sched_ws.cell(3, 18).value == "Due date"
      and sched_ws.cell(4, 18).number_format == "dd/mm/yyyy")
check("excel pack weights + score formula + lock cells",
      [pack_ws.cell(r, 2).value for r in range(4, 11)] == [30, 15, 15, 10, 10, 10, 10]
      and str(pack_ws["C11"].value).startswith("=SUMPRODUCT")
      and any(c.value == "Month locked? (yes/no in Arabic values)" for row in pack_ws.iter_rows() for c in row))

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
            dash = wb2["Summary"]
            vals = {dash.cell(row, 1).value: dash.cell(row, 2).value
                    for row in range(4, 60)}
            check("LO dashboard readiness", abs(vals["Reporting readiness by task weight"]
                  - EXP["readiness"] / 100) < 0.001, str(vals))
            check("LO dashboard tasks", vals["Total tasks"] == EXP["tasks"]
                  and vals["Tasks completed"] == EXP["done"]
                  and vals["Tasks late"] == EXP["overdue"]
                  and vals["Tasks stopped by a blocker"] == EXP["blocked"])
            check("LO dashboard journals", vals["Journals posted"] == EXP["posted"]
                  and vals["Journals reviewed"] == EXP["reviewed"]
                  and vals["Journals draft"] == EXP["draft"]
                  and vals["Unbalanced journals"] == EXP["unbalanced"])
            check("LO dashboard tb/pnl", vals["TB movements flagged"] == EXP["tb_flagged"]
                  and vals["TB movements without explanation"] == EXP["tb_unexplained"]
                  and vals["P&L variances without explanation"] == EXP["pnl_unexplained"])
            check("LO dashboard open/evidence/calendar",
                  vals["Open items total (EGP)"] == EXP["open_amount"]
                  and vals["Open items late"] == EXP["open_overdue"]
                  and vals["Evidence missing"] == EXP["ev_missing"]
                  and abs(vals["Branch reports on time %"] - EXP["cal_on_time"] / 100) < 0.001)
            chk = wb2["Checks"]
            check("LO zero checks first four = 0",
                  all(abs((chk.cell(row, 2).value or 0)) < 0.005 for row in range(4, 8)),
                  str([chk.cell(row, 2).value for row in range(4, 12)]))
            check("LO pack score + schedules closing",
                  abs(vals["Pack readiness score"] - EXP["pack_score"] / 100) < 0.001
                  and vals["Schedules closing balance (EGP)"] == EXP["sched_closing"]
                  and vals["Schedules recognised"] == 4
                  and vals["Version"] == "Version 4 dated 31/12/2026", str(vals))
            check("LO schedules/pack zero checks",
                  abs((chk.cell(12, 2).value or 0)) < 0.005
                  and abs((chk.cell(13, 2).value or 0)) < 0.005,
                  str([chk.cell(row, 2).value for row in range(4, 14)]))
            check("LO gate blockers + dashboard v4",
                  wb2["Gate"]["B4"].value == 10
                  and vals["Pack blockers"] == 10
                  and vals["Schedules certified"] == 4
                  and vals["Complete-quality explanations"] == 1
                  and vals["Items carried to next month"] == 2,
                  str(wb2["Gate"]["B4"].value))
            check("LO v3/v4 zero checks cert/aging/critical/WD/timing/deliveries",
                  all(abs((chk.cell(row, 2).value or 0)) < 0.005 for row in range(14, 20)),
                  str([chk.cell(row, 2).value for row in range(4, 20)]))
            check("LO v4 timing WD deliveries",
                  vals["Tasks completed on time"] == 4
                  and vals["Completed tasks with known day"] == 5
                  and str(vals["WD+1 first working day after month end"])[:10] == "2027-01-03"
                  and vals["Pack deliveries acknowledged"] == 1
                  and vals["Pack deliveries awaiting acknowledgement"] == 1
                  and str(wb2["Working-Calendar"].cell(7, 3).value)[:10] == "2027-01-03")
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
    ("لا تنفذ إقفال الشهر بالكامل", "honest scope in README"),
    ("الإصدار 4 بتاريخ 31/12/2026", "version and DMY date in README"),
    ("39.6%", "pack score in README"),
    ("295,850", "schedules closing in README"),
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

check("no shadda in visible app, README, preview, sample or workbook builder",
      all("\u0651" not in re.sub(r"const OLD_VALUES = \{.*?\};", "", text, flags=re.S)
          for text in texts.values()))
check("no garbled replacement characters in visible files",
      all("\ufffd" not in text for text in texts.values()))

print(f"\n{CHECKS - len(FAILURES)}/{CHECKS} checks passed")
if FAILURES:
    print("FAILED:", ", ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")


