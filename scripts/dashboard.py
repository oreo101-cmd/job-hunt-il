#!/usr/bin/env python3
"""
Interactive job-hunt dashboard — a live page you can act on.

A spreadsheet tells you things but makes you hunt for them. This serves the
same tracker as a page with buttons: triage new candidates, see which CV
packages are written but not sent, chase stale applications, and launch a
crawl — without opening Excel.

Runs entirely on your machine. No account, no server, no telemetry. Stdlib
http.server + openpyxl, both already required.

Run:  python dashboard.py            then open http://127.0.0.1:8765

Security notes:
- Binds 127.0.0.1 only. Never 0.0.0.0 — the write and run endpoints would be
  remotely callable.
- Writes are whitelisted to specific (sheet, column) pairs. No arbitrary cell
  writes even though the caller is local.
- Runnable jobs are a fixed dict. No arbitrary command execution.
"""
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime, date
from http.server import BaseHTTPRequestHandler, HTTPServer

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import jh_config

_CFG = jh_config.load()
HOST = "127.0.0.1"                      # NEVER 0.0.0.0 — see security notes
PORT = int(_CFG.get("dashboard_port", 8765))
TRACKER = _CFG["tracker"]
WORKDIR = _CFG["workdir"]
SCRIPTS = os.path.dirname(os.path.abspath(__file__))

# Columns, 1-indexed. Verified against the live tracker.
CAND = {"date": 1, "company": 2, "role": 3, "location": 4, "score": 6,
        "strengths": 7, "gaps": 8, "url": 10, "status": 12, "cvfolder": 14, "gencv": 15}
APPS = {"date": 1, "company": 2, "role": 3, "score": 5, "status": 8, "notes": 9}

# Only these (sheet, column) pairs may be written. Everything else is refused.
WRITABLE = {("Candidates", CAND["status"]), ("Candidates", CAND["gencv"]),
            ("Applications", APPS["status"])}

JOBS = {
    "sync":           [sys.executable, os.path.join(SCRIPTS, "sync_tracker.py")],
    "generate":       [sys.executable, os.path.join(SCRIPTS, "generate_applications.py")],
    "crawl_jobify":   [sys.executable, os.path.join(SCRIPTS, "crawl_jobify.py")],
    "crawl_linkedin": [sys.executable, os.path.join(SCRIPTS, "crawl_linkedin.py")],
}

IN_PLAY = ("Phone Screen", "Interview", "Offer")
PRE_FEATURE = "(pre-feature)"
STALE_DAYS = 14
# Applied this long ago with no acknowledgment at all = almost certainly
# ghosted. Terminal, like Rejected — but it's the USER's call to mark it, so
# the dashboard only suggests it and never sets it automatically.
GHOSTED_DAYS = 30

_job = {"name": None, "running": False, "output": "", "rc": None}


# ── helpers ──────────────────────────────────────────────────────────────────
def excel_locked():
    """True if Excel has the tracker open (~$ lock file present)."""
    d, n = os.path.dirname(TRACKER), os.path.basename(TRACKER)
    return os.path.exists(os.path.join(d, "~$" + n))


def open_tracker(write=False):
    """Read via temp copy when locked (same trick the brief uses); writes need
    the file free, so callers must check excel_locked() first."""
    if write:
        return openpyxl.load_workbook(TRACKER)
    try:
        return openpyxl.load_workbook(TRACKER, read_only=False, data_only=True)
    except PermissionError:
        tmp = os.path.join(os.environ.get("TEMP", "."), "dash_tracker_copy.xlsx")
        shutil.copy2(TRACKER, tmp)
        return openpyxl.load_workbook(tmp, data_only=True)


def parse_date(s):
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(s).strip(), fmt).date()
        except (ValueError, TypeError):
            pass
    return None


def read_tracker():
    wb = open_tracker()
    apps, cands = [], []

    ws = wb["Applications"]
    for i, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        if not row[APPS["company"] - 1]:
            continue
        status = str(row[APPS["status"] - 1] or "").strip()
        d = parse_date(row[APPS["date"] - 1])
        age = (date.today() - d).days if d else None
        apps.append({
            "row": i, "company": str(row[APPS["company"] - 1]),
            "role": str(row[APPS["role"] - 1] or ""),
            "score": row[APPS["score"] - 1], "status": status, "age": age,
            "in_play": status in IN_PLAY,
            "stale": (status == "Applied" and age is not None
                      and STALE_DAYS <= age < GHOSTED_DAYS),
            "ghosting": (status == "Applied" and age is not None
                         and age >= GHOSTED_DAYS),
        })

    ws = wb["Candidates"]
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row[CAND["company"] - 1]:
            continue
        if str(row[CAND["status"] - 1] or "").strip() != "New":
            continue
        try:
            score = int(row[CAND["score"] - 1])
        except (TypeError, ValueError):
            continue
        strengths = str(row[CAND["strengths"] - 1] or "")
        cvf = str(row[CAND["cvfolder"] - 1] or "").strip()
        cands.append({
            "row": i, "company": str(row[CAND["company"] - 1]),
            "role": str(row[CAND["role"] - 1] or ""),
            "location": str(row[CAND["location"] - 1] or ""),
            "score": score,
            "strengths": strengths[:200],
            "gaps": str(row[CAND["gaps"] - 1] or "")[:200],
            "url": str(row[CAND["url"] - 1] or ""),
            "gencv": str(row[CAND["gencv"] - 1] or "").strip().upper(),
            # "(pre-feature)" is a SENTINEL meaning "predates CV generation,
            # never process" — the opposite of done. bool(cvf) alone tagged 38
            # rows as "CV done" that have no package at all.
            "done": bool(cvf) and cvf != PRE_FEATURE,
            "prefeature": cvf == PRE_FEATURE,
            "cvfolder": cvf,
            # score is a placeholder at the floor, not a real judgment —
            # these need rescoring and must never be hidden by the filter.
            "failed": "FAILED" in strengths.upper(),
            "date": str(row[CAND["date"] - 1] or ""),
        })
    wb.close()
    # A generated-but-unsent CV package is its own pipeline stage: work already
    # paid for, waiting on a human action. Split it out so it can't hide among
    # untriaged candidates (and can't be filtered away by the score slider).
    ready = [c for c in cands if c["done"]]
    cands = [c for c in cands if not c["done"]]
    today_ = date.today()
    for c in ready:
        d = parse_date(c["date"])
        c["waiting"] = (today_ - d).days if d else None
    ready.sort(key=lambda c: (-(c["waiting"] or 0), -c["score"]))
    cands.sort(key=lambda c: (not c["failed"], -c["score"], c["company"]))
    apps.sort(key=lambda a: (not a["in_play"], not a["ghosting"], not a["stale"], a["company"]))
    return apps, cands, ready


def run_job(name):
    cmd = JOBS[name]
    _job.update(name=name, running=True, output="", rc=None)

    def worker():
        try:
            p = subprocess.Popen(cmd, cwd=os.path.dirname(cmd[1]),
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                 text=True, encoding="utf-8", errors="replace")
            for line in p.stdout:
                _job["output"] = (_job["output"] + line)[-8000:]
            p.wait()
            _job["rc"] = p.returncode
        except Exception as exc:
            _job["output"] += f"\nERROR: {exc}"
            _job["rc"] = -1
        finally:
            _job["running"] = False

    threading.Thread(target=worker, daemon=True).start()


# ── http ─────────────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass  # quiet

    def _send(self, code, body, ctype="application/json"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", f"{ctype}; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.path == "/":
            return self._send(200, PAGE, "text/html")
        if self.path.startswith("/api/data"):
            apps, cands, ready = read_tracker()
            return self._send(200, json.dumps({
                "apps": apps, "cands": cands, "ready": ready,
                "locked": excel_locked(),
                "now": datetime.now().strftime("%H:%M"),
            }))
        if self.path == "/api/job":
            return self._send(200, json.dumps(_job))
        return self._send(404, "{}")

    def do_POST(self):
        n = int(self.headers.get("Content-Length", 0))
        try:
            body = json.loads(self.rfile.read(n) or "{}")
        except json.JSONDecodeError:
            return self._send(400, json.dumps({"error": "bad json"}))

        if self.path == "/api/update":
            sheet, row, col, val = (body.get("sheet"), int(body.get("row", 0)),
                                    int(body.get("col", 0)), body.get("value"))
            if (sheet, col) not in WRITABLE:
                return self._send(403, json.dumps({"error": "column not writable"}))
            if excel_locked():
                return self._send(409, json.dumps({"error": "Close the tracker in Excel first"}))
            wb = open_tracker(write=True)
            wb[sheet].cell(row=row, column=col).value = val if val != "" else None
            wb.save(TRACKER)
            wb.close()
            return self._send(200, json.dumps({"ok": True}))

        if self.path == "/api/openfolder":
            rel = str(body.get("folder", ""))
            base = os.path.abspath(_CFG["output_dir"])
            target = os.path.abspath(os.path.join(base, rel.replace("/", os.sep)))
            # never let a tracker value escape the job-hunt folder
            if not target.startswith(base) or not os.path.isdir(target):
                return self._send(404, json.dumps({"error": f"not found: {rel}"}))
            os.startfile(target)
            return self._send(200, json.dumps({"ok": True}))

        if self.path == "/api/run":
            name = body.get("job")
            if name not in JOBS:
                return self._send(403, json.dumps({"error": "unknown job"}))
            if _job["running"]:
                return self._send(409, json.dumps({"error": f"{_job['name']} still running"}))
            if name in ("sync", "generate") and excel_locked():
                return self._send(409, json.dumps({"error": "Close the tracker in Excel first"}))
            run_job(name)
            return self._send(200, json.dumps({"ok": True}))

        return self._send(404, "{}")


PAGE = r"""<!doctype html><html><head><meta charset="utf-8">
<title>Job hunt dashboard</title>
<style>
:root{--bg:#0f1115;--card:#171a21;--line:#252a34;--fg:#e6e8ec;--dim:#8b93a1;
--good:#3fb950;--warn:#d29922;--bad:#f85149;--acc:#58a6ff}
@media(prefers-color-scheme:light){:root{--bg:#f6f7f9;--card:#fff;--line:#e3e6ea;
--fg:#1a1d23;--dim:#666e7a;--acc:#0969da}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);
font:14px/1.5 -apple-system,Segoe UI,system-ui,sans-serif}
header{position:sticky;top:0;background:var(--bg);border-bottom:1px solid var(--line);
padding:12px 20px;display:flex;gap:16px;align-items:center;flex-wrap:wrap;z-index:5}
h1{font-size:16px;margin:0;font-weight:600}
.pill{background:var(--card);border:1px solid var(--line);border-radius:20px;
padding:3px 11px;font-size:12px;color:var(--dim)}
main{padding:20px;max-width:1100px;margin:0 auto;display:grid;gap:20px}
section{background:var(--card);border:1px solid var(--line);border-radius:10px;overflow:hidden}
h2{font-size:13px;margin:0;padding:11px 16px;border-bottom:1px solid var(--line);
text-transform:uppercase;letter-spacing:.06em;color:var(--dim)}
.row{padding:11px 16px;border-bottom:1px solid var(--line);display:flex;gap:12px;
align-items:center;flex-wrap:wrap}.row:last-child{border-bottom:none}
.row:hover{background:rgba(127,127,127,.05)}
.grow{flex:1;min-width:220px}.co{font-weight:600}.sub{color:var(--dim);font-size:12px}
.score{font-weight:700;min-width:34px;text-align:center;border-radius:5px;padding:2px 6px;font-size:12px}
.s80{background:rgba(63,185,80,.15);color:var(--good)}.s70{background:rgba(210,153,34,.15);color:var(--warn)}
.s0{background:rgba(139,147,161,.12);color:var(--dim)}
button{background:var(--card);color:var(--fg);border:1px solid var(--line);border-radius:6px;
padding:5px 11px;font-size:12px;cursor:pointer;font-family:inherit}
button:hover{border-color:var(--acc);color:var(--acc)}button:disabled{opacity:.4;cursor:default}
button.on{background:var(--acc);color:#fff;border-color:var(--acc)}
select{background:var(--card);color:var(--fg);border:1px solid var(--line);
border-radius:6px;padding:4px 8px;font-size:12px;font-family:inherit}
a{color:var(--acc);text-decoration:none}a:hover{text-decoration:underline}
.tag{font-size:11px;padding:2px 7px;border-radius:4px;background:rgba(88,166,255,.15);color:var(--acc)}
.tag.stale{background:rgba(248,81,73,.15);color:var(--bad)}
.banner{padding:10px 16px;background:rgba(248,81,73,.12);color:var(--bad);font-size:13px}
.legend{padding:8px 16px;border-bottom:1px solid var(--line);font-size:11.5px;color:var(--dim)}
.legend b{color:var(--fg);font-weight:600}
.legend code{background:rgba(127,127,127,.12);padding:1px 5px;border-radius:4px}
.slider{display:flex;align-items:center;gap:7px;font-size:12px;color:var(--dim)}
.slider b{color:var(--fg);min-width:20px;text-align:right}
.slider input{width:120px;accent-color:var(--acc)}
.dim{color:var(--dim);font-size:11.5px}
.tag.fail{background:rgba(210,153,34,.18);color:var(--warn)}
.tag.pre{background:rgba(139,147,161,.15);color:var(--dim)}
#log{white-space:pre-wrap;font:11px/1.45 ui-monospace,Consolas,monospace;color:var(--dim);
padding:12px 16px;max-height:240px;overflow:auto;margin:0}
.empty{padding:16px;color:var(--dim);font-size:13px}
</style></head><body>
<header>
  <h1>Job hunt</h1>
  <span class="pill" id="p-play">–</span>
  <span class="pill" id="p-stale">–</span>
  <span class="pill" id="p-ready">–</span>
  <span class="pill" id="p-new">–</span>
  <label class="slider" title="Hide candidates scoring below this. Drag to 0 to see everything.">
    min score <b id="thr">70</b>
    <input type="range" id="minscore" min="0" max="95" step="5" value="70" oninput="setThr(this.value)">
    <span id="shown" class="dim"></span>
  </label>
  <span style="flex:1"></span>
  <button title="Reload the tracker and re-fetch email now (email is otherwise cached 10 min)." onclick="load(1)">Refresh</button>
  <button title="Search Jobify360 for new jobs and score them. Opens a real Chrome window; log in if asked." onclick="run('crawl_jobify')">Crawl Jobify</button>
  <button title="Search LinkedIn Israel for new jobs and score them. Opens a real Chrome window; log in if asked." onclick="run('crawl_linkedin')">Crawl LinkedIn</button>
  <button title="Write CV + cover letter packages for every candidate marked queue CV. Tracker must be closed in Excel." onclick="run('generate')">Generate CVs</button>
  <button title="Promote candidates whose status you set to Applied/Interview/etc into the Applications sheet." onclick="run('sync')">Sync</button>
</header>
<div id="lock"></div>
<main>
  <section><h2>In play &amp; stale</h2>
    <div class="legend"><b>In play</b> = Phone Screen / Interview / Offer ·
    <b>stale</b> = Applied, no reply 14-29 days, worth a follow-up ·
    <b>likely ghosted</b> = 30+ days, never acknowledged — set status to <b>Ghosted</b> to close it ·
    changing the dropdown writes straight to the Applications sheet</div><div id="apps" class="empty">loading…</div></section>
  <section><h2>Ready to apply</h2>
    <div class="legend">CV + cover letter already written, <b>not sent yet</b>.
    <b>open folder</b> shows the files · <b>Applied</b> marks it sent and moves it
    to the Applications sheet on the next Sync · amber = waiting 3+ days</div>
    <div id="ready" class="empty">loading…</div></section>
  <section><h2>New candidates</h2>
    <div class="legend">
      <b>score</b> = fit vs your profile (green 80+, amber 70+) ·
      <b>queue CV</b> = mark it for an application (sets <code>Gen CV = Y</code>), then hit
      <b>Generate CVs</b> above to actually write them ·
      <b>CV done</b> = package already written ·
      <b>skip</b> = hide it (sets <code>Status = Skip</code>, nothing is deleted)
    </div>
    <div id="cands" class="empty">loading…</div></section>
  <section id="jobsec" style="display:none"><h2 id="jobtitle">Job</h2><pre id="log"></pre></section>
</main>
<script>
const $=s=>document.querySelector(s), esc=t=>(t||"").replace(/[<>&]/g,c=>({'<':'&lt;','>':'&gt;','&':'&amp;'}[c]));
const cls=s=>s>=80?'s80':s>=70?'s70':'s0';
let D={};

async function load(force){
  const r=await fetch('/api/data'+(force?'?refresh=1':'')); D=await r.json();
  $('#lock').innerHTML = D.locked ? '<div class="banner">Tracker is open in Excel. Close it to change statuses or run jobs.</div>' : '';
  const play=D.apps.filter(a=>a.in_play), stale=D.apps.filter(a=>a.stale),
        ghost=D.apps.filter(a=>a.ghosting);
  $('#p-play').textContent=play.length+' in play';
  $('#p-stale').textContent=stale.length+' stale'+(ghost.length?', '+ghost.length+' ghosted':'');
  $('#p-new').textContent=D.cands.length+' new';


  const rel=[...play,...ghost,...stale];
  $('#apps').innerHTML = rel.length ? rel.map(a=>`<div class="row">
      <div class="grow"><div class="co" dir="auto">${esc(a.company)}</div>
      <div class="sub" dir="auto">${esc(a.role)}</div></div>
      ${a.ghosting?`<span class="tag stale" title="Applied ${a.age} days ago with no acknowledgment at all. Probably ghosted — set the status to Ghosted to close it out.">likely ghosted · ${a.age}d</span>`:''}
      ${a.stale?`<span class="tag stale">${a.age}d no reply</span>`:''}
      <select onchange="upd('Applications',${a.row},8,this.value)">
        ${['Draft','Applied','Phone Screen','Interview','Offer','Rejected','Ghosted','Withdrawn']
          .map(s=>`<option${s===a.status?' selected':''}>${s}</option>`).join('')}
      </select></div>`).join('') : '<div class="empty">Nothing in play.</div>';

  $('#p-ready').textContent = D.ready.length + ' to send';
  $('#ready').innerHTML = D.ready.length ? D.ready.map(r=>`<div class="row">
      <span class="score ${cls(r.score)}">${r.score}</span>
      <div class="grow">
        <div class="co" dir="auto">${esc(r.company)} — ${r.url?`<a href="${esc(r.url)}" target="_blank">${esc(r.role)}</a>`:esc(r.role)}</div>
        <div class="sub" dir="auto">${esc(r.location)}</div>
      </div>
      ${r.waiting>=3?`<span class="tag stale" title="Package written ${r.waiting} days ago and still not sent.">waiting ${r.waiting}d</span>`:''}
      <button title="Open the folder with the CV and cover letter." onclick="openFolder('${esc(r.cvfolder)}')">open folder</button>
      <button title="Mark as applied. Moves to the Applications sheet on the next Sync." onclick="upd('Candidates',${r.row},12,'Applied')">Applied</button>
      <button title="Not pursuing this after all." onclick="upd('Candidates',${r.row},12,'Skip')">skip</button>
    </div>`).join('') : '<div class="empty">Nothing waiting to be sent.</div>';

  renderCands();
}

async function openFolder(folder){
  const r = await fetch('/api/openfolder',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({folder})});
  if(!r.ok) alert((await r.json()).error);
}

function setThr(v){ localStorage.setItem('minscore', v); $('#thr').textContent=v; renderCands(); }

function renderCands(){
  const thr = +(localStorage.getItem('minscore') ?? 70);
  $('#minscore').value = thr; $('#thr').textContent = thr;
  // SCORING FAILED rows are placeholders at the floor, not real judgments —
  // they're always shown so they can't be silently filtered into oblivion.
  const vis = D.cands.filter(c => c.failed || c.score >= thr);
  $('#shown').textContent = `showing ${vis.length} of ${D.cands.length}`;
  $('#cands').innerHTML = vis.length ? vis.slice(0,60).map(c=>`<div class="row">
      <span class="score ${cls(c.score)}">${c.score}</span>
      <div class="grow">
        <div class="co" dir="auto">${esc(c.company)} — ${c.url?`<a href="${esc(c.url)}" target="_blank">${esc(c.role)}</a>`:esc(c.role)}</div>
        <div class="sub" dir="auto">${esc(c.location)} · ${esc(c.strengths).slice(0,120)}</div>
      </div>
      ${c.failed?'<span class="tag fail" title="Scoring failed for this job — the number is a placeholder, not a real fit score. Re-run a crawl or rescore manually.">needs rescore</span>':''}
      ${c.prefeature?'<span class="tag pre" title="Predates CV generation. Marked (pre-feature) so the generator skips it.">pre-feature</span>':''}
      ${c.done?'<span class="tag" title="A CV + cover letter already exist for this job (CV Folder is set).">CV done</span>':
        `<button class="${c.gencv==='Y'?'on':''}" title="${c.gencv==='Y'?'Queued. Click Generate CVs above to write it.':'Mark this job for an application (Gen CV = Y). Nothing is written until you click Generate CVs above.'}" onclick="upd('Candidates',${c.row},15,'${c.gencv==='Y'?'':'Y'}')">
          ${c.gencv==='Y'?'queued':'queue CV'}</button>`}
      <button title="Hide this from the list (Status = Skip). The row stays in the tracker; nothing is deleted." onclick="upd('Candidates',${c.row},12,'Skip')">skip</button>
    </div>`).join('') : `<div class="empty">Nothing at ${thr}+. Drag the slider down to see lower scores.</div>`;
}

async function upd(sheet,row,col,value){
  const r=await fetch('/api/update',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({sheet,row,col,value})});
  if(!r.ok){ alert((await r.json()).error); return; }
  load();
}

async function run(job){
  const r=await fetch('/api/run',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({job})});
  if(!r.ok){ alert((await r.json()).error); return; }
  $('#jobsec').style.display=''; $('#jobtitle').textContent=job; poll();
}

async function poll(){
  const j=await (await fetch('/api/job')).json();
  $('#log').textContent=j.output||'starting…';
  $('#log').scrollTop=$('#log').scrollHeight;
  $('#jobtitle').textContent=j.name+(j.running?' — running':` — done (exit ${j.rc})`);
  if(j.running) setTimeout(poll,1000); else load();
}
load();
setInterval(()=>{ if(!$('#jobsec').textContent.includes('running')) load(); },120000);
</script></body></html>"""


if __name__ == "__main__":
    print(f"Dashboard: http://{HOST}:{PORT}   (Ctrl+C to stop)")
    print("Everything runs locally. Nothing is uploaded.")
    if excel_locked():
        print("NOTE: tracker is open in Excel — reads work, writes will be refused.")
    # --no-browser: used by the at-logon task, which shouldn't pop a window
    # every time you sign in.
    if "--no-browser" not in sys.argv:
        threading.Timer(1.0, lambda: webbrowser.open(f"http://{HOST}:{PORT}")).start()
    HTTPServer((HOST, PORT), Handler).serve_forever()
