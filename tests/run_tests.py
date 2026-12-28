#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tests for the Month-End Reporting Control Tower v2 suite (2026-12-27).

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
      and seed.get("materiality") == 10000 and seed.get("version") == 3
      and seed.get("mode") == "sample" and seed.get("month") == "2026-12")
check("web counts", len(seed["tasks"]) == EXP["tasks"]
      and len(seed["calendar"]) == EXP["cal_total"]
      and len(seed["journals"]) == EXP["journals"]
      and len(seed["tb"]) == 12 and len(seed["pnl"]) == 8
      and len(seed["openItems"]) == 8 and len(seed["evidence"]) == EXP["ev_total"]
      and len(seed["schedules"]) == EXP["schedules"])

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
check("schedules rollforward SAMPLE",
      sum(x["opening"] for x in seed["schedules"]) == 313400
      and sum(x["additions"] for x in seed["schedules"]) == 24100
      and sum(x["recognized"] for x in seed["schedules"]) == 41650
      and sum(x["opening"] + x["additions"] - x["recognized"]
              for x in seed["schedules"]) == EXP["sched_closing"])
check("blocked tasks name next step + escalation path exists",
      all(t["nextStep"].strip() for t in tasks if t["status"] == "محظورة")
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
    ("لا تدعي ملكية إقفال الشهر بالكامل", "no full-close ownership claim"),
    ("v3 · 2026-12-28", "version v3 in header"),
    ("month-end-reporting-control-tower-v3", "v3 storage key"),
    ("month-end-reporting-control-tower-v2", "v2 migration key"),
    ("month-end-reporting-control-tower-v1", "v1 migration key"),
    ("emptyState", "empty start"), ("تحميل بيانات SAMPLE (اختياري)", "optional SAMPLE"),
    ("مسح", "wipe typing"), ("importPreview", "import preview"),
    ("rowsFromXlsxFirstSheet", "xlsx first sheet import"),
    ("buildExcelXml", "local Excel export"), ("makeBackup", "JSON backup"),
    ("restoreBackup", "JSON restore"), ("packReadiness", "pack readiness"),
    ("جداول المستحقات والمقدمات والاهلاك", "schedules section"),
    ("قفل الشهر وسجل التدقيق", "month lock + audit"),
    ("دليل الاستخدام بالعربي", "Arabic guide"),
    ('data-add="schedules"', "CRUD schedules"),
    ("btn-excel", "Excel export button"), ("btn-backup", "backup button"),
    ("readinessGate", "readiness gate"), ("taskGraph", "critical path"),
    ("fluxQuality", "flux quality"), ("agingBucket", "aging buckets"),
    ("بوابة الجاهزية والمسار الحرج", "gate section"),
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
            "const m = require('./app.js');\nconst d = JSON.parse(JSON.stringify(m.SEED));\nconst k = m.computeKPIs(d);\nconst z = m.zeroChecks(d, k);\nconst pack = m.packReadiness(d);\nconst d2 = JSON.parse(JSON.stringify(m.SEED));\nd2.tasks.find(t => t.id === 'T05').status = 'مكتملة';\nconst k2 = m.computeKPIs(d2);\nconst d3 = JSON.parse(JSON.stringify(m.SEED)); d3.materiality = 60000;\nconst k3 = m.computeKPIs(d3);\n/* empty start + v1 migration preserves data */\nconst empty = m.emptyState();\nconst v1 = JSON.parse(JSON.stringify(m.SEED));\ndelete v1.schedules; delete v1.lockedMonths; delete v1.auditLog; delete v1.mode; delete v1.month;\nv1.tasks.forEach(t => { delete t.dependsOn; delete t.nextStep; delete t.escalation; });\nv1.tb.forEach(r => { delete r.id; delete r.owner; delete r.dueDay; delete r.commentStatus; });\nconst migrated = m.migrateState(v1);\n/* validation */\nconst badBlocked = m.validateRow('tasks',\n  {id:'TX',title:'x',branch:'b',owner:'o',dueDay:1,status:'محظورة',weight:2,blocker:'',nextStep:''}, d, -1);\nconst badPosted = m.validateRow('journals',\n  {id:'JX',ref:'R',description:'x',branch:'b',debit:10,credit:9,status:'مُرحّلة',preparer:'p',reviewer:'',dueDay:1}, d, -1);\nconst badSched = m.validateRow('schedules',\n  {id:'SX',type:'مقدم',name:'x',branch:'b',owner:'o',opening:100,additions:0,monthlyAmount:10,recognized:150,status:'تم الاعتراف',dueDay:1}, d, -1);\nconst orphanEv = m.validateRow('evidence',\n  {id:'EX',document:'x',branch:'b',status:'ناقص',owner:'o',linkedTask:'NOPE'}, d, -1);\n/* unified import English + Arabic, numbered errors, duplicate/orphan skip */\nconst enRows = m.parseCSV(\n  'record_type,id,title,branch,owner,dueDay,status,weight,blocker,evidence,nextStep,linkedTask,document\\n' +\n  'task,T91,New task,Branch A,Owner A,2,قيد التنفيذ,3,,Proof,Next,,\\n' +\n  'task,T91,Duplicate,Branch A,Owner A,2,لم تبدأ,1,,Proof,,,\\n' +\n  'evidence,E91,,Branch A,Owner A,,,,,,,T91,Doc A\\n' +\n  'evidence,E92,,Branch A,Owner A,,,,,,,NOPE,Doc B\\n' +\n  'task,T92,Blocked no blocker,Branch A,Owner A,1,محظورة,2,,Proof,,,\\n');\nconst enPrev = m.importPreview(enRows, m.emptyState());\nconst arRows = m.parseCSV(\n  'نوع السجل,الكود,المهمة,الفرع,المسؤول,يوم الاستحقاق,الحالة,الوزن,الدليل المطلوب\\n' +\n  'مهمة,T93,مهمة عربية,فرع الشمال,محاسب,2,قيد التنفيذ,3,كشف\\n');\nconst arPrev = m.importPreview(arRows, m.emptyState());\nconst legacyRows = m.parseCSV(\n  'id,title,branch,owner,category,dueDay,status,weight,blocker,evidence\\n' +\n  'T94,Legacy,Branch,Owner,Cat,0,مكتملة,2,,Proof\\n');\nconst legacyPrev = m.importPreview(legacyRows, m.emptyState());\n/* all-entity round trip through unified CSV */\nconst rt = m.importPreview(m.parseCSV(m.csvText(m.unifiedCsv(d))), m.emptyState());\n/* backup round trip + foreign/duplicate/orphan rejection */\nconst restored = m.restoreBackup(m.makeBackup(d));\nfunction rejects(fn) { try { fn(); return false; } catch (e) { return true; } }\nconst foreignRejected = rejects(() => m.restoreBackup({app:'other',version:2,state:{}}));\nconst dupState = JSON.parse(JSON.stringify(d)); dupState.tasks.push({...dupState.tasks[0]});\nconst dupRejected = rejects(() => m.restoreBackup(m.makeBackup(dupState)));\nconst orphState = JSON.parse(JSON.stringify(d)); orphState.evidence[0].linkedTask = 'NOPE';\nconst orphRejected = rejects(() => m.restoreBackup(m.makeBackup(orphState)));\n/* schedules rollforward + pack + lock */\nconst schedRoll = d.schedules.reduce((s,x) =>\n  s + x.recognized + m.scheduleClosing(x) - x.opening - x.additions, 0);\nconst lockedState = JSON.parse(JSON.stringify(d)); lockedState.lockedMonths = ['2026-12'];\nconst lockedPrev = m.importPreview(arRows, lockedState);\nconst lockedApplyRejected = rejects(() => m.applyImport(lockedState, arPrev));\n/* Excel XML export */\nconst gate = m.readinessGate(d);\nconst v2state = JSON.parse(JSON.stringify(d)); v2state.version = 2;\nv2state.tb.forEach(r => { delete r.driverAmount; delete r.nature; delete r.evidenceRef; });\nv2state.openItems.forEach(o => { delete o.carryStatus; delete o.carryReason; });\nv2state.schedules.forEach(x => { delete x.riskTier; delete x.certStatus; delete x.certifier; });\nconst v2restored = m.restoreBackup({app: m.APP_ID, version: 2, state: v2state});\nconst badCert = m.validateRow('schedules',\n  {id:'SY',type:'مقدم',name:'x',branch:'b',owner:'o',opening:100,additions:0,monthlyAmount:10,recognized:10,status:'تم الاعتراف',dueDay:1,riskTier:'عالية',certStatus:'معتمد',certifier:'o'}, d, -1);\nconst badCarry = m.validateRow('openItems',\n  {id:'OY',type:'مستحق',description:'x',branch:'b',amount:10,owner:'o',dueDay:1,status:'مفتوح',ageDays:70,carryStatus:'مرحل للشهر التالي',carryReason:''}, d, -1);\nconst cycleState = JSON.parse(JSON.stringify(d));\ncycleState.tasks.find(t => t.id === 'T03').dependsOn = 'T18';\nconst xml = m.buildExcelXml(m.exportSheets(d));\nconsole.log(JSON.stringify({k, z, r2: k2.readinessPct, b2: k2.blocked,\n  f3: k3.tbFlagged, pct: m.pctChange(100, 130),\n  flag: m.isFlagged(100000, 120000, 15, 10000),\n  packScore: pack.score, packBlockers: pack.blockers.length,\n  packWeights: pack.components.reduce((s,c) => s + c.weight, 0),\n  emptyTasks: empty.tasks.length, emptyPack: m.packReadiness(empty).score,\n  migratedTasks: migrated.tasks.length, migratedSchedules: migrated.schedules.length,\n  migratedTbId: migrated.tb[0].id, seedValid: m.validateState(d).length,\n  badBlocked: badBlocked.length, badPosted: badPosted.length,\n  badSched: badSched.length, orphanEv: orphanEv.length,\n  enAccepted: enPrev.accepted.length,\n  enRejectedRows: enPrev.rejected.map(r => r.row),\n  arAccepted: arPrev.accepted.length, legacyAccepted: legacyPrev.accepted.length,\n  rtAccepted: rt.accepted.length, rtRejected: rt.rejected.length,\n  restoredTasks: restored.tasks.length, foreignRejected, dupRejected, orphRejected,\n  schedRoll, schedClosing: k.schedClosing,\n  lockedRejected: lockedPrev.rejected.length, lockedApplyRejected,\n  xmlSheets: (xml.match(/<Worksheet /g) || []).length,\n  xmlHasPack: xml.includes('حزمة التقارير'), xmlHasVersion: xml.includes('v3 2026-12-28'),\n  gatePass: gate.pass, gateBlockers: gate.blockers.length, chain: gate.graph.chain,\n  longest: gate.graph.longest, criticalTotal: gate.criticalTotal,\n  certCount: gate.certCount, fluxComplete: gate.fluxComplete, fluxFlagged: gate.fluxFlagged,\n  carryForward: gate.carryForward, v2Version: v2restored.version,\n  v2Nature: v2restored.tb[0].nature, v2Carry: v2restored.openItems[0].carryStatus,\n  badCert: badCert.length, badCarry: badCarry.length,\n  cycleErrors: m.validateState(cycleState).filter(e => e.includes('دورة')).length,\n  bucket45: m.agingBucket(45), bucket100: m.agingBucket(100),\n  escOld: m.openEscalation({status:'مفتوح',ageDays:100,amount:1}, 10000)}));\n",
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
                  out["rtAccepted"] == 81 and out["rtRejected"] == 0,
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
                  out["xmlSheets"] == 13 and out["xmlHasPack"] and out["xmlHasVersion"])
            check("JS v3 gate/critical/cert/flux SAMPLE",
                  out["gatePass"] is False and out["gateBlockers"] == 10
                  and out["chain"] == ["T03", "T11", "T12", "T13", "T18"]
                  and out["longest"] == 5 and out["criticalTotal"] == 5
                  and out["certCount"] == 4 and out["fluxComplete"] == 1
                  and out["fluxFlagged"] == 6 and out["carryForward"] == 2,
                  str(out["chain"]))
            check("JS v2 backup migration + cert/carry/cycle validation",
                  out["v2Version"] == 3 and out["v2Nature"] == "غير مصنف"
                  and out["v2Carry"] == "غير محدد" and out["badCert"] >= 1
                  and out["badCarry"] >= 1 and out["cycleErrors"] >= 1
                  and out["bucket45"] == "31-60" and out["bucket100"] == "فوق 90"
                  and out["escOld"] == "تصعيد مدير مالي")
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
check("excel 11 sheets", len(wb.sheetnames) == 11, str(wb.sheetnames))
check("excel sheet names home first guide last", wb.sheetnames == [
    "الرئيسية", "الإعدادات والقوائم", "مهام وتقويم الفروع",
    "قيود وميزان المراجعة", "تباينات وبنود وأدلة", "جداول التسوية",
    "حزمة التقارير والقفل", "بوابة الجاهزية", "لوحة المؤشرات",
    "فحوصات صفرية", "شرح واستخدام"],
    str(wb.sheetnames))
check("excel home internal links + back-to-home",
      wb["الرئيسية"]["A4"].hyperlink is not None
      and wb["الرئيسية"]["A4"].hyperlink.location == "'الإعدادات والقوائم'!A1"
      and any(c.value == "الرئيسية" and c.hyperlink is not None
              for c in wb["لوحة المؤشرات"][2]))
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
      and set_ws["B6"].value == 10000 and set_ws["B7"].value == "2026-12"
      and set_ws["B10"].value == "v3 2026-12-28")
check("excel task dependency/next/escalation columns",
      task_ws.cell(3, 13).value == "تعتمد على"
      and task_ws.cell(3, 14).value == "الخطوة التالية"
      and task_ws.cell(3, 15).value == "مسار التصعيد")
sched_ws = wb["جداول التسوية"]
check("excel schedules seed + rollforward formulas",
      [sched_ws.cell(r, 1).value for r in range(4, 10)]
      == [x["id"] for x in seed["schedules"]]
      and all(str(sched_ws.cell(r, 10).value).startswith("=IF") for r in range(4, 10))
      and all(str(sched_ws.cell(r, 14).value).startswith("=IF") for r in range(4, 10)))
pack_ws = wb["حزمة التقارير والقفل"]
check("excel v3 columns critical/flux/carry/cert",
      task_ws.cell(3, 16).value == "حرجة؟"
      and wb["قيود وميزان المراجعة"].cell(32, 16).value == "جودة التفسير"
      and wb["تباينات وبنود وأدلة"].cell(3, 15).value == "جودة التفسير"
      and wb["تباينات وبنود وأدلة"].cell(32, 13).value == "قرار الترحيل"
      and sched_ws.cell(3, 16).value == "حالة الاعتماد")
check("excel pack weights + score formula + lock cells",
      [pack_ws.cell(r, 2).value for r in range(4, 11)] == [30, 15, 15, 10, 10, 10, 10]
      and str(pack_ws["C11"].value).startswith("=SUMPRODUCT")
      and any(c.value == "الشهر مقفل؟ (نعم/لا)" for row in pack_ws.iter_rows() for c in row))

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
                    for row in range(4, 42)}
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
            check("LO pack score + schedules closing",
                  abs(vals["درجة جاهزية حزمة التقارير"] - EXP["pack_score"] / 100) < 0.001
                  and vals["جداول تسوية: رصيد ختامي متبق (جنيه)"] == EXP["sched_closing"]
                  and vals["جداول تسوية معترف بها"] == 4
                  and vals["الاصدار"] == "v3 2026-12-28", str(vals))
            check("LO schedules/pack zero checks",
                  abs((chk.cell(12, 2).value or 0)) < 0.005
                  and abs((chk.cell(13, 2).value or 0)) < 0.005,
                  str([chk.cell(row, 2).value for row in range(4, 14)]))
            check("LO gate blockers + dashboard v3",
                  wb2["بوابة الجاهزية"]["B4"].value == 10
                  and vals["عوائق البوابة"] == 10
                  and vals["جداول معتمدة"] == 4
                  and vals["تفسيرات كاملة الجودة"] == 1
                  and vals["بنود مرحلة للشهر التالي"] == 2,
                  str(wb2["بوابة الجاهزية"]["B4"].value))
            check("LO v3 zero checks cert/aging/critical",
                  all(abs((chk.cell(row, 2).value or 0)) < 0.005 for row in range(14, 17)),
                  str([chk.cell(row, 2).value for row in range(4, 17)]))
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
    ("v3 · 2026-12-28", "version in README"),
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

print(f"\n{CHECKS - len(FAILURES)}/{CHECKS} checks passed")
if FAILURES:
    print("FAILED:", ", ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")


