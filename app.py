#!/usr/bin/env python3
"""
12twenty Automation Manager
Local-only web dashboard for running 12twenty Python scripts.
"""
from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime
from pathlib import Path
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.error import URLError
from urllib.parse import urlparse
from urllib.request import urlopen

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
SCRIPT_DIR = APP_DIR / "library" / "scripts"
EXCEL_DIR = APP_DIR / "library" / "excels"
CONFIG_DIR = APP_DIR / "library" / "task_configs"
LOG_DIR = APP_DIR / "run_logs"
STOP_DIR = APP_DIR / "stop"
HOST = "127.0.0.1"
PORT = 8765
DEBUG_PORT = 9222
AUTOMATION_PROFILE_NAME = "chrome-automation-profile"
BASE_URL = os.environ.get("TWELVETWENTY_BASE_URL", "https://your-school.admin.12twenty.com").rstrip("/")
TWELVETWENTY_URL = f"{BASE_URL}/Companies#/Companies"

for folder in [SCRIPT_DIR, EXCEL_DIR, CONFIG_DIR, LOG_DIR, STOP_DIR]:
    folder.mkdir(parents=True, exist_ok=True)

LOCK = threading.Lock()
STATE = {
    "process": None,
    "status": "idle",
    "started_at": "",
    "ended_at": "",
    "command": [],
    "script": "",
    "excel": "",
    "live": False,
    "supports_stop_file": False,
    "stop_requested": False,
    "returncode": None,
    "log_lines": [],
    "log_path": "",
    "stop_file": str(STOP_DIR / "12twenty_stop_requested.txt"),
}


def stamp():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def clean_name(name: str, default="file") -> str:
    name = Path(name or default).name
    name = re.sub(r"[^A-Za-z0-9._()\- ]+", "_", name).strip()
    return name or default


def unique_path(folder: Path, filename: str) -> Path:
    p = folder / clean_name(filename)
    if not p.exists():
        return p
    i = 2
    while True:
        candidate = folder / f"{p.stem}_{i}{p.suffix}"
        if not candidate.exists():
            return candidate
        i += 1


def optional_local_path(value: str) -> str:
    value = str(value or "").strip().strip('"')
    if not value:
        return ""
    return str(Path(os.path.expandvars(value)).expanduser())


def script_text(name: str) -> str:
    p = SCRIPT_DIR / clean_name(name)
    if not p.exists() or p.suffix.lower() != ".py":
        return ""
    return p.read_text(encoding="utf-8", errors="replace")


def supports(name: str, option: str) -> bool:
    return option in script_text(name)


def description(name: str) -> str:
    text = script_text(name)
    m = re.search(r'^\s*(?:"""|\'\'\')(.+?)(?:"""|\'\'\')', text, re.S)
    if not m:
        return ""
    doc = re.sub(r"\s+", " ", m.group(1)).strip()
    return doc[:260] + ("..." if len(doc) > 260 else "")


def files(folder: Path, suffixes):
    out = []
    for p in sorted(folder.iterdir(), key=lambda x: x.name.lower()):
        if p.name.startswith("~$"):
            continue
        if p.is_file() and p.suffix.lower() in suffixes:
            item = {"name": p.name, "modified": datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")}
            if folder == SCRIPT_DIR:
                item["description"] = description(p.name)
                item["supports_stop_file"] = supports(p.name, "--stop-file")
                item["supports_log_dir"] = supports(p.name, "--log-dir")
                item["supports_max_load_more"] = supports(p.name, "--max-load-more")
                item["supports_cdp_url"] = supports(p.name, "--cdp-url")
                item["supports_build_index_only"] = supports(p.name, "--build-index-only")
                item["supports_use_index"] = supports(p.name, "--use-index")
                item["supports_index_csv"] = supports(p.name, "--index-csv")
            out.append(item)
    return out


def task_configs():
    out = []
    for p in sorted(CONFIG_DIR.glob("*.json"), key=lambda x: x.name.lower()):
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            continue
        if not isinstance(data, dict):
            continue
        script = clean_name(data.get("script", ""))
        if not script:
            continue
        data["script"] = script
        data["config_file"] = p.name
        out.append(data)
    return out


def log(line: str):
    with LOCK:
        STATE["log_lines"].append(line)
        path = STATE.get("log_path")
    if path:
        try:
            with open(path, "a", encoding="utf-8", errors="replace") as f:
                f.write(line + "\n")
        except Exception:
            pass


def windows_creationflags(*, no_window: bool = True, new_process_group: bool = False) -> int:
    if os.name != "nt":
        return 0
    flags = 0
    if no_window:
        flags |= getattr(subprocess, "CREATE_NO_WINDOW", 0)
    if new_process_group:
        flags |= getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    return flags


def build_command(payload):
    script = clean_name(payload.get("script", ""))
    excel = clean_name(payload.get("excel", ""))
    script_path = SCRIPT_DIR / script
    excel_path = EXCEL_DIR / excel
    if not script_path.exists():
        raise ValueError(f"Script not found: {script}")
    if not excel_path.exists():
        raise ValueError(f"Excel not found: {excel}")

    max_rows = str(payload.get("max_rows") or "5")
    max_load_more = str(payload.get("max_load_more") or "2")
    status_filter = str(payload.get("status_filter") or "Not Completed")
    live = bool(payload.get("live"))
    index_mode = str(payload.get("index_mode") or "normal").strip().lower()
    index_csv = optional_local_path(payload.get("index_csv") or "")

    if not re.fullmatch(r"\d+", max_rows):
        raise ValueError("Max rows must be a non-negative integer.")
    if not re.fullmatch(r"\d+", max_load_more):
        raise ValueError("Max load more must be a non-negative integer.")
    if index_mode not in ("normal", "build", "use"):
        raise ValueError("Unknown match index mode.")
    if live and index_mode == "build":
        raise ValueError("Build match index only does not save website or Excel changes. Switch Live mode off.")

    stop_file = STOP_DIR / "12twenty_stop_requested.txt"
    try:
        stop_file.unlink(missing_ok=True)
    except Exception:
        pass

    cmd = [sys.executable, "-u", str(script_path), "--excel", str(excel_path), "--max-rows", max_rows]
    if supports(script, "--max-load-more"):
        cmd += ["--max-load-more", max_load_more]
    if supports(script, "--status-filter"):
        cmd += ["--status-filter", status_filter]
    if supports(script, "--log-dir"):
        cmd += ["--log-dir", str(LOG_DIR)]
    if supports(script, "--cdp-url"):
        cmd += ["--cdp-url", f"http://localhost:{DEBUG_PORT}"]
    if index_mode == "build":
        if not supports(script, "--build-index-only"):
            raise ValueError("This function does not support building a match index.")
        cmd.append("--build-index-only")
        if index_csv:
            if not supports(script, "--index-csv"):
                raise ValueError("This function cannot choose a custom match index CSV path.")
            cmd += ["--index-csv", index_csv]
    elif index_mode == "use":
        if not supports(script, "--use-index"):
            raise ValueError("This function does not support running from a saved match index.")
        if not index_csv:
            raise ValueError("Paste the saved match index CSV path before running from an index.")
        if not Path(index_csv).exists():
            raise ValueError(f"Match index CSV not found: {index_csv}")
        cmd += ["--use-index", index_csv]
    script_supports_stop = supports(script, "--stop-file")
    if script_supports_stop:
        cmd += ["--stop-file", str(stop_file)]
    if live:
        cmd.append("--live")
    return cmd, stop_file, script_supports_stop


def reader(proc):
    assert proc.stdout is not None
    for line in proc.stdout:
        log(line.rstrip("\r\n"))
    rc = proc.wait()
    with LOCK:
        STATE["process"] = None
        STATE["returncode"] = rc
        STATE["ended_at"] = stamp()
        STATE["status"] = "completed" if rc == 0 else "failed"
    log("")
    log(f"[manager] Process ended with return code {rc}.")


def start_run(payload):
    with LOCK:
        proc = STATE.get("process")
        if proc is not None and proc.poll() is None:
            raise ValueError("A script is already running.")

    cmd, stop_file, script_supports_stop = build_command(payload)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = LOG_DIR / f"manager_{Path(cmd[2]).stem}_{ts}.txt"

    with LOCK:
        STATE.update({
            "process": None,
            "status": "starting",
            "started_at": stamp(),
            "ended_at": "",
            "command": cmd,
            "script": Path(cmd[2]).name,
            "excel": Path(cmd[4]).name,
            "live": "--live" in cmd,
            "supports_stop_file": script_supports_stop,
            "stop_requested": False,
            "returncode": None,
            "log_lines": [],
            "log_path": str(log_path),
            "stop_file": str(stop_file),
        })

    log("[manager] Starting run")
    log("[manager] Mode: " + ("LIVE" if "--live" in cmd else "DRY RUN"))
    log("[manager] Script: " + Path(cmd[2]).name)
    log("[manager] Excel: " + Path(cmd[4]).name)
    log("[manager] Command: " + " ".join(f'\"{c}\"' if " " in c else c for c in cmd))
    log("[manager] Safe stop: " + ("supported" if script_supports_stop else "not supported; stop will terminate process"))
    log("-" * 90)

    flags = windows_creationflags(no_window=True, new_process_group=True)
    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    proc = subprocess.Popen(
        cmd,
        cwd=str(APP_DIR),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        stdin=subprocess.DEVNULL,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
        env=env,
        creationflags=flags,
    )
    with LOCK:
        STATE["process"] = proc
        STATE["status"] = "running"
    threading.Thread(target=reader, args=(proc,), daemon=True).start()
    return {"ok": True}


def stop_run():
    with LOCK:
        proc = STATE.get("process")
        script_supports_stop = STATE.get("supports_stop_file")
        stop_file = Path(STATE.get("stop_file") or STOP_DIR / "12twenty_stop_requested.txt")
        STATE["stop_requested"] = True
    if proc is None or proc.poll() is not None:
        return {"ok": True, "message": "No running script."}
    if script_supports_stop:
        stop_file.write_text("stop\n", encoding="utf-8")
        log("[manager] Stop requested. Safe-stop file created; the script should stop between rows.")
        return {"ok": True, "message": "Safe stop requested."}
    log("[manager] Stop requested. This script has no safe-stop support, so the process is being terminated.")
    try:
        proc.terminate()
    except Exception:
        proc.kill()
    return {"ok": True, "message": "Terminate requested."}


def current_script_running() -> bool:
    """
    Return True only when the managed automation child process is still alive.
    Also clears stale process state if the child already exited but the reader
    thread has not updated STATE yet.
    """
    with LOCK:
        proc = STATE.get("process")
        status = STATE.get("status")

        if status not in ("starting", "running"):
            STATE["process"] = None
            return False

        if proc is None:
            return False

        try:
            rc = proc.poll()
        except Exception:
            STATE["process"] = None
            if STATE.get("status") == "running":
                STATE["status"] = "unknown"
            return False

        if rc is None:
            return True

        STATE["process"] = None
        STATE["returncode"] = rc
        if STATE.get("status") in ("starting", "running"):
            STATE["ended_at"] = stamp()
            STATE["status"] = "completed" if rc == 0 else "failed"
        return False


def shutdown_manager(server):
    time.sleep(0.75)
    server.shutdown()


def open_chrome(dashboard_url: str | None = None):
    """
    Open the automation Chrome profile.

    V8 behavior:
    If dashboard_url is supplied, Chrome is launched directly with the automation profile and these URLs:
      Tab 1: 12twenty Companies page
      Tab 2: Automation Manager dashboard

    This opens the manager and the automated 12twenty site as tabs in the same
    automation Chrome profile/window when possible. The scripts are patched to select the 12twenty tab by URL so they do
    not accidentally automate the manager tab.
    """
    userprofile = os.environ.get("USERPROFILE", str(Path.home()))
    path_chrome = shutil.which("chrome") or shutil.which("chrome.exe")
    candidates = [
        Path(path_chrome) if path_chrome else None,
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        Path(userprofile) / "AppData" / "Local" / "Google" / "Chrome" / "Application" / "chrome.exe",
    ]
    chrome = next((p for p in candidates if p and p.exists()), None)
    if not chrome:
        raise ValueError("Could not find chrome.exe in common locations.")

    profile_dir = Path(userprofile) / AUTOMATION_PROFILE_NAME
    profile_dir.mkdir(parents=True, exist_ok=True)

    # Open 12twenty first and the dashboard second so the dashboard stays visible.
    # The task scripts can still control the 12twenty tab in the background.
    urls = [TWELVETWENTY_URL]
    if dashboard_url:
        urls.append(dashboard_url)

    subprocess.Popen(
        [
            str(chrome),
            f"--remote-debugging-port={DEBUG_PORT}",
            f"--user-data-dir={profile_dir}",
            *urls,
        ],
        cwd=str(APP_DIR),
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=windows_creationflags(no_window=True),
    )
    return {
        "ok": True,
        "message": (
            f"Automation Chrome opened on port {DEBUG_PORT} "
            "with 12twenty and the manager as tabs in Automation Chrome."
            if dashboard_url else
            f"Automation Chrome opened on port {DEBUG_PORT}."
        ),
        "profile": str(profile_dir),
        "url": TWELVETWENTY_URL,
        "dashboard_url": dashboard_url or "",
    }

PAGE = r'''<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>12twenty Automation Manager</title>
<style>
:root{
  --bg:#0b0b10;--panel:#15131d;--panel2:#1d1a29;--line:#332c45;--muted:#a9a3bb;--text:#f6f3ff;
  --purple:#5b2bbf;--purple2:#7c4dff;--green:#19a76f;--red:#d94b5b;--amber:#c99a35;--blue:#3b82f6
}
*{box-sizing:border-box}
body{margin:0;background:radial-gradient(circle at top left,rgba(91,43,191,.24),transparent 34%),var(--bg);color:var(--text);font-family:"Segoe UI",Arial,sans-serif;overflow:hidden}
header{height:72px;padding:0 24px;background:rgba(13,12,18,.92);border-bottom:1px solid var(--line);display:flex;align-items:center;justify-content:space-between}
h1{margin:0;font-size:20px;font-weight:700}.brand{display:flex;align-items:center;gap:12px}.sub{color:var(--muted);margin-top:4px;font-size:13px}.top-actions{display:flex;gap:8px;align-items:center}
main{display:grid;grid-template-columns:430px 1fr;gap:18px;padding:18px;height:calc(100vh - 72px);overflow:hidden}main>section{min-height:0}
.card{background:linear-gradient(180deg,rgba(29,26,41,.98),rgba(20,18,29,.98));border:1px solid var(--line);border-radius:8px;box-shadow:0 18px 50px rgba(0,0,0,.28)}
.panel{padding:18px;overflow:auto;scrollbar-color:#66588a #15131d}
.panel-head{display:flex;align-items:flex-start;justify-content:space-between;gap:12px;margin-bottom:14px}.panel-title{font-size:15px;font-weight:700}.section-title{font-size:11px;text-transform:uppercase;letter-spacing:.08em;color:#c7bdf3;margin:18px 0 8px}
.field{margin-top:12px}label{display:block;color:#d7d0ea;font-size:12px;font-weight:600;margin-bottom:6px}
select,input{width:100%;height:38px;padding:8px 10px;border-radius:7px;border:1px solid #443a5e;background:#0f0e15;color:var(--text)}
select:focus,input:focus{outline:2px solid rgba(124,77,255,.45);border-color:var(--purple2)}
button{border:1px solid transparent;height:38px;padding:0 13px;border-radius:8px;cursor:pointer;font-weight:700;color:white;background:#383247}button:hover{filter:brightness(1.08)}
.primary{background:var(--green)}.danger{background:var(--red)}.gray{background:#332e41;border-color:#4a415f}.warn{background:var(--purple);border-color:#7b5bd3}
.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.split{display:grid;grid-template-columns:1fr 1fr;gap:10px}.small{font-size:12px;color:var(--muted);line-height:1.45}
.check{display:flex;gap:8px;align-items:center;margin:6px 6px 0 0;color:#ddd6f3;font-size:13px}.check input{width:auto;height:auto;margin:0}
.desc,.files{background:#100f17;border:1px solid #342d46;border-radius:8px;color:#dcd6ee}.desc{margin-top:8px;padding:10px;font-size:12px;max-height:118px;overflow:auto}.files{margin-top:10px;max-height:220px;overflow:auto;padding:8px;font-size:12px}
.file-row{display:flex;justify-content:space-between;gap:8px;border-top:1px solid #2a2538;padding:6px 0}.file-row:first-child{border-top:0}.muted{color:#948da7}
.pill{display:inline-flex;align-items:center;border:1px solid #4b4167;background:#171421;border-radius:999px;padding:5px 9px;font-size:12px;color:#ded8ef;margin:2px 4px 2px 0}
.status-card{padding:14px 16px;margin-bottom:12px}.status-grid{display:grid;grid-template-columns:minmax(180px,1fr) 2fr;gap:12px;align-items:start}.status-label{font-size:11px;text-transform:uppercase;letter-spacing:.08em;color:#9b91b5;margin-bottom:5px}.command{font-family:Consolas,"Courier New",monospace;font-size:12px;color:#bab2cb;word-break:break-word}

/* V3 progress dashboard */
.dashboard{padding:16px;margin-bottom:12px}
.dash-top{display:flex;justify-content:space-between;gap:14px;align-items:flex-start;margin-bottom:12px}
.dash-title{font-size:16px;font-weight:800}.dash-sub{font-size:12px;color:var(--muted);margin-top:3px}
.progress-shell{height:34px;background:#0f0e15;border:1px solid #3c3452;border-radius:999px;overflow:hidden;position:relative}
.progress-bar{height:100%;width:0%;background:linear-gradient(90deg,var(--purple2),var(--green));transition:width .35s ease}
.progress-text{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;font-family:'Nunito','Arial Rounded MT Bold','Segoe UI Rounded','Trebuchet MS',Arial,sans-serif;font-size:15px;font-weight:900;letter-spacing:.02em;text-shadow:0 1px 3px #000}
.metrics{display:grid;grid-template-columns:repeat(5,minmax(90px,1fr));gap:10px;margin-top:12px}
.metric{background:#100f17;border:1px solid #342d46;border-radius:8px;padding:10px}
.metric .label{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#9b91b5;margin-bottom:5px}
.metric .value{font-size:20px;font-weight:800}
.metric.good .value{color:#37d399}.metric.warn .value{color:#f2bd49}.metric.bad .value{color:#ff7282}.metric.blue .value{color:#70a7ff}
.current-card{margin-top:12px;background:#100f17;border:1px solid #342d46;border-radius:8px;padding:12px}
.current-grid{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.current-label{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#9b91b5;margin-bottom:4px}
.current-value{font-size:14px;font-weight:700;min-height:19px;word-break:break-word}
.activity{margin-top:12px;display:block}
.activity-list{background:#100f17;border:1px solid #342d46;border-radius:8px;padding:10px;min-height:118px;overflow:hidden}
.activity-title{font-size:11px;text-transform:uppercase;letter-spacing:.08em;color:#c7bdf3;margin-bottom:8px}
.activity-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.activity-row{font-size:12px;color:#ddd6f3;border:1px solid #2a2538;border-radius:8px;padding:9px;display:flex;gap:10px;justify-content:space-between;min-height:72px;background:#0e0d14}
.activity-row:first-of-type{border-top:1px solid #2a2538}
.result-badge{align-self:flex-start;border-radius:999px;padding:2px 7px;font-size:10px;font-weight:800;white-space:nowrap}
.result-ok{background:rgba(25,167,111,.18);color:#45df9f;border:1px solid rgba(25,167,111,.35)}
.result-dry{background:rgba(124,77,255,.18);color:#b8a2ff;border:1px solid rgba(124,77,255,.35)}
.result-warn{background:rgba(201,154,53,.18);color:#ffd071;border:1px solid rgba(201,154,53,.35)}
.result-bad{background:rgba(217,75,91,.18);color:#ff8a98;border:1px solid rgba(217,75,91,.35)}
.tabs{display:flex;gap:8px;margin-bottom:8px}
.tab{height:32px;padding:0 12px;background:#272238;border:1px solid #3a324e;color:#dcd6ee;border-radius:8px}
.tab.active{background:var(--purple);border-color:var(--purple2)}
.console{display:flex;flex-direction:column;min-height:230px;height:calc(100vh - 310px);overflow:hidden}.console.compact{display:none}.console.raw-focus{height:calc(100vh - 245px)}
.console-head{height:46px;flex:0 0 auto;padding:0 14px;border-bottom:1px solid #302942;display:flex;align-items:center;justify-content:space-between;background:#15131d}.console-title{font-weight:800;font-size:13px}.console-sub{font-size:11px;color:var(--muted);margin-top:2px}.console-tools{display:flex;align-items:center;gap:8px}
.log{flex:1;overflow:auto;white-space:pre-wrap;font:13px/1.42 Consolas,"Courier New",monospace;background:#0e0d14;color:#e9e3f8;padding:14px;scrollbar-color:#66588a #15131d}.log:empty:before{content:"Raw output will appear here. You can keep this hidden unless debugging.";color:#766f86}
.control-strip{padding:12px 14px;border-top:1px solid #302942;background:#15131d}.library-note{margin-top:10px;padding:9px 10px;background:rgba(91,43,191,.12);border:1px solid rgba(124,77,255,.25);border-radius:8px;color:#cbc2e7}

/* V9 function cards + live confirmation modal */
.task-grid{display:grid;grid-template-columns:1fr;gap:10px;margin-top:8px}
.task-card{height:auto;text-align:left;padding:13px 13px;border-radius:12px;background:linear-gradient(180deg,#201b2e,#161421);border:1px solid #403653;display:block;color:var(--text);box-shadow:0 10px 24px rgba(0,0,0,.16)}
.task-card:hover{filter:none;border-color:#7c4dff;transform:translateY(-1px)}
.task-card.active{border-color:#7c4dff;background:linear-gradient(180deg,rgba(91,43,191,.38),rgba(22,20,33,.98));box-shadow:0 0 0 2px rgba(124,77,255,.18),0 16px 34px rgba(0,0,0,.25)}
.task-kicker{font-size:10px;text-transform:uppercase;letter-spacing:.09em;color:#bfb4ee;margin-bottom:5px}
.task-title{font-size:14px;font-weight:850;letter-spacing:.01em}
.task-desc{font-size:12px;line-height:1.35;color:#bfb8d6;margin-top:5px}
.task-meta{display:flex;gap:7px;flex-wrap:wrap;margin-top:9px}.task-chip{font-size:10px;padding:4px 7px;border-radius:999px;background:rgba(124,77,255,.14);border:1px solid rgba(124,77,255,.24);color:#d8d0ff}
.script-select-hidden{display:none}
.live-box{margin-top:12px;padding:12px;border-radius:12px;background:linear-gradient(180deg,rgba(32,27,46,.96),rgba(18,16,27,.96));border:1px solid #443a5e;display:flex;align-items:center;justify-content:space-between;gap:14px}
.live-box.live-active{border-color:#d94b5b;box-shadow:0 0 0 2px rgba(217,75,91,.12)}
.live-title{font-size:13px;font-weight:850}.live-sub{font-size:12px;color:var(--muted);margin-top:3px;line-height:1.35}
.index-box{margin-top:12px;padding:12px;border-radius:12px;background:#100f17;border:1px solid #342d46}
.index-box .field:first-child{margin-top:0}
.switch{position:relative;display:inline-flex;align-items:center;margin:0;width:58px;height:32px;flex:0 0 auto}
.switch input{opacity:0;width:0;height:0}
.slider{position:absolute;cursor:pointer;inset:0;background:#3b334d;border:1px solid #5a4d76;border-radius:999px;transition:.18s}
.slider:before{content:"";position:absolute;height:24px;width:24px;left:3px;top:3px;background:#eee8ff;border-radius:50%;transition:.18s;box-shadow:0 5px 12px rgba(0,0,0,.32)}
.switch input:checked + .slider{background:#d94b5b;border-color:#f17282}
.switch input:checked + .slider:before{transform:translateX(26px)}
.modal-overlay{position:fixed;inset:0;background:rgba(4,3,8,.72);backdrop-filter:blur(9px);z-index:9999;display:flex;align-items:center;justify-content:center;padding:22px}
.modal-card{width:min(540px,94vw);border-radius:18px;border:1px solid #5a4d76;background:radial-gradient(circle at top left,rgba(124,77,255,.22),transparent 38%),linear-gradient(180deg,#211b31,#12101b);box-shadow:0 28px 90px rgba(0,0,0,.55);padding:22px}
.modal-top{display:flex;gap:14px;align-items:flex-start}.modal-icon{width:42px;height:42px;border-radius:14px;display:flex;align-items:center;justify-content:center;background:rgba(217,75,91,.18);border:1px solid rgba(217,75,91,.45);color:#ff9aa5;font-weight:950;font-size:22px;flex:0 0 auto}
.modal-title{font-size:19px;font-weight:900;margin:0 0 6px}.modal-copy{color:#cfc7e8;font-size:13px;line-height:1.48;margin:0}
.modal-summary{margin:16px 0;padding:12px;border-radius:12px;background:rgba(15,14,21,.82);border:1px solid #342c48}
.modal-row{display:grid;grid-template-columns:110px 1fr;gap:10px;font-size:12px;padding:5px 0}.modal-row span:first-child{color:#a9a3bb}.modal-row span:last-child{font-weight:750;color:#f6f3ff;overflow-wrap:anywhere}
.modal-actions{display:flex;gap:10px;justify-content:flex-end;margin-top:16px}.modal-actions button{height:40px}.modal-actions .danger{background:#d94b5b}

.hidden{display:none}
@media(max-width:1100px){.metrics{grid-template-columns:repeat(3,1fr)}.activity{grid-template-columns:1fr}}
@media(max-width:980px){body{overflow:auto}main{height:auto;grid-template-columns:1fr;overflow:visible}.console{height:58vh}.status-grid,.current-grid{grid-template-columns:1fr}.split{grid-template-columns:1fr}header{height:auto;gap:12px;align-items:flex-start;flex-direction:column;padding:16px}}
</style>
</head>
<body>
<header>
<div class="brand"><div><h1>12twenty Automation Manager</h1><div class="sub">Local automation dashboard</div></div></div>
<div class="top-actions">
<button class="gray" onclick="refreshAll()">Refresh</button>
<button class="warn" onclick="openChrome()">Open 12twenty Chrome</button>
<button class="gray" onclick="shutdownManager()">Close Manager</button>
</div>
</header>
<main>
<section class="card panel">
<div class="panel-head"><div><div class="section-title" style="margin-top:0">Workflow</div><div class="panel-title">Run Setup</div></div><span class="pill" id="runStatus"></span></div>

<div class="field"><label>Choose function</label>
<div id="taskCards" class="task-grid"></div>
<select id="script" class="script-select-hidden" onchange="showScriptInfo()"></select>
<div id="scriptDesc" class="desc"></div></div>

<div class="field"><label>Excel file</label>
<select id="excel"></select></div>

<div class="split">
<div class="field"><label>Max rows</label><input id="maxRows" type="number" min="0" value="5"></div>
<div class="field"><label>Max load more</label><input id="maxLoadMore" type="number" min="0" value="2"></div>
</div>

<div class="field"><label>Status filter</label>
<input id="statusFilter" type="text" value="Not Completed"></div>

<div id="indexWorkflowSection" class="index-box hidden">
<div class="field"><label>Match-finding mode</label>
<select id="indexMode" onchange="syncIndexWorkflow()">
<option value="normal">Normal run</option>
<option value="build">Build match index only</option>
<option value="use">Run from saved match index</option>
</select></div>
<div id="indexCsvField" class="field hidden"><label>Match index CSV path</label>
<input id="indexCsv" type="text" placeholder="Optional save path, or paste an existing CSV path"></div>
<div class="small">Index mode appears only for functions that support it. Build the index first, check it, then run from the saved index in dry run before using Live mode.</div>
</div>

<div id="liveModeBox" class="live-box">
<div><div id="liveModeLabel" class="live-title">Dry run mode</div>
<div id="liveModeHint" class="live-sub">No website or Excel changes will be saved unless Live mode is switched on.</div></div>
<label class="switch" title="Toggle live mode"><input id="live" type="checkbox" onchange="syncLiveSwitch()"><span class="slider"></span></label>
</div>

<div class="section-title">Controls</div>
<div class="row">
<button class="primary" onclick="startRun()">Start</button>
<button class="danger" onclick="stopRun()">Stop</button>
<button class="gray" onclick="clearLog()">Clear visible log</button>
<label class="check"><input id="followLog" type="checkbox" checked onchange="followLog=this.checked;if(followLog)scrollLogToBottom()"> Follow raw log</label>
</div>

<div class="library-note small">Dry run is default. The dashboard now summarizes progress visually; raw CMD-style output is still available below for debugging.</div>

<div class="section-title">Library</div>
<div><span class="pill" id="scriptCount"></span><span class="pill" id="excelCount"></span></div>
<div class="files" id="libraryList"></div>
</section>

<section>
<div class="card status-card">
<div class="status-grid">
<div><div class="status-label">Current Status</div><div id="statusBox">Status: idle</div></div>
<div><div class="status-label">Command</div><div id="cmdBox" class="command"></div></div>
</div>
</div>

<div class="card dashboard">
<div class="dash-top">
<div><div class="dash-title">Run Dashboard</div><div class="dash-sub" id="dashSummary">Start a run to see progress.</div></div>
<span class="pill" id="modePill">Ready</span>
</div>

<div class="progress-shell"><div id="progressBar" class="progress-bar"></div><div id="progressText" class="progress-text">0%</div></div>

<div class="metrics">
<div class="metric blue"><div class="label">Selected</div><div class="value" id="mSelected">0</div></div>
<div class="metric good"><div class="label">Processed</div><div class="value" id="mProcessed">0</div></div>
<div class="metric good"><div class="label">Completed</div><div class="value" id="mOk">0</div></div>
<div class="metric warn"><div class="label">Not Found</div><div class="value" id="mNotFound">0</div></div>
<div class="metric bad"><div class="label">Errors</div><div class="value" id="mErrors">0</div></div>
</div>

<div class="current-card">
<div class="current-grid">
<div><div class="current-label">Current Row</div><div class="current-value" id="currentRow">—</div></div>
<div><div class="current-label">Current Company / Item</div><div class="current-value" id="currentCompany">—</div></div>
<div><div class="current-label">Current Action</div><div class="current-value" id="currentAction">Waiting</div></div>
<div><div class="current-label">Last Result</div><div class="current-value" id="lastResult">—</div></div>
</div>
</div>

<div class="activity">
<div class="activity-list"><div class="activity-title">Recent Results</div><div id="recentResults" class="activity-grid"></div></div>
</div>
</div>

<div class="tabs">
<button id="tabDashboard" class="tab active" onclick="showDashboardView()">Dashboard</button>
<button id="tabRaw" class="tab" onclick="showRawOnly()">Raw Log</button>
</div>

<div class="card console compact">
<div class="console-head"><div><div class="console-title">Raw Debug Log</div><div class="console-sub">Same output as CMD, kept for troubleshooting</div></div><div class="console-tools"><span class="pill" id="consoleMode">Ready</span></div></div>
<div id="log" class="log" onscroll="setFollowFromScroll()"></div>
<div class="control-strip small">Output is saved in <span class="muted">run_logs</span> for each run.</div>
</div>
</section>
</main>


<div id="liveConfirmOverlay" class="modal-overlay hidden" role="dialog" aria-modal="true" aria-labelledby="liveConfirmTitle">
<div class="modal-card">
<div class="modal-top">
<div class="modal-icon">!</div>
<div>
<h2 id="liveConfirmTitle" class="modal-title">Confirm live update</h2>
<p class="modal-copy">Live mode will save changes inside 12twenty and update the selected Excel. Dry run is safer for checking the rows first.</p>
</div>
</div>
<div class="modal-summary">
<div class="modal-row"><span>Function</span><span id="modalTask">—</span></div>
<div class="modal-row"><span>Excel</span><span id="modalExcel">—</span></div>
<div class="modal-row"><span>Max rows</span><span id="modalRows">—</span></div>
<div class="modal-row"><span>Status filter</span><span id="modalStatusFilter">—</span></div>
<div class="modal-row"><span>Match mode</span><span id="modalIndexMode">Normal run</span></div>
<div id="modalIndexCsvRow" class="modal-row hidden"><span>Index CSV</span><span id="modalIndexCsv">-</span></div>
</div>
<div class="modal-actions">
<button class="gray" onclick="closeLiveConfirm()">Cancel</button>
<button class="danger" onclick="confirmLiveStart()">Run Live Update</button>
</div>
</div>
</div>

<script>

const TASK_DEFINITIONS=[
  {script:'AddStudentGroupPastDataTagsToJobListings.py',title:'Past Data Tags',subtitle:'Job postings',desc:'Adds missing Past BBA, Past MSc, and Past MBA student group tags to job postings.',chips:['Student Groups','Job Listings']},
  {script:'AddRealEstateIndustryTagToJobListings.py',title:'Real Estate Industry',subtitle:'Job postings',desc:'Adds the Real Estate industry tag to matching job postings.',chips:['Industry','Job Listings']},
  {script:'AddRealEstateIndustryTagToEmployers.py',title:'Real Estate Industry',subtitle:'Employers',desc:'Adds Real Estate to the employer profile Industry field.',chips:['Industry','Employers']}
];
let pendingLivePayload=null;
let taskConfigs=[];

function dashboardScripts(){
  return library.scripts;
}

function taskMetaForScript(name){
  const configured=taskConfigs.find(t=>t.script===name);
  if(configured){
    return {
      script:name,
      title:configured.title||configured.task_name||name,
      subtitle:configured.subtitle||configured.category||'Function',
      desc:configured.description||configured.desc||'Runs this function from the library.',
      chips:configured.chips||[]
    }
  }
  return TASK_DEFINITIONS.find(t=>t.script===name)||{
    script:name,
    title:(name||'Custom script').replace(/\.py$/i,'').replace(/([a-z])([A-Z])/g,'$1 $2'),
    subtitle:'Custom function',
    desc:'Runs this script from the library.',
    chips:['Custom']
  }
}

function renderTaskCards(selected){
  const el=document.getElementById('taskCards');
  const scripts=dashboardScripts();
  if(!el)return;
  if(!scripts.length){el.innerHTML='<div class="small">No scripts found in the library.</div>';return}
  el.innerHTML=scripts.map(f=>{
    const t=taskMetaForScript(f.name),active=f.name===selected?' active':'';
    return `<button type="button" class="task-card${active}" data-script="${esc(f.name)}" onclick="selectTask(this.dataset.script)">
      <div class="task-kicker">${esc(t.subtitle)}</div>
      <div class="task-title">${esc(t.title)}</div>
      <div class="task-desc">${esc(t.desc)}</div>
      <div class="task-meta">${(t.chips||[]).map(c=>`<span class="task-chip">${esc(c)}</span>`).join('')}</div>
    </button>`
  }).join('')
}

function selectTask(name){
  const ss=document.getElementById('script');
  if([...ss.options].some(o=>o.value===name))ss.value=name;
  renderTaskCards(ss.value);
  showScriptInfo()
}

function syncLiveSwitch(){
  const box=document.getElementById('liveModeBox');
  const label=document.getElementById('liveModeLabel');
  const hint=document.getElementById('liveModeHint');
  if(!box||!label||!hint||!document.getElementById('live'))return;
  box.classList.toggle('live-active',live.checked);
  label.textContent=live.checked?'Live mode ON':'Dry run mode';
  hint.textContent=live.checked
    ?'Changes will be saved in 12twenty and the Excel will be updated after each row.'
    :'No website or Excel changes will be saved unless Live mode is switched on.';
}

function syncIndexWorkflow(){
  const section=document.getElementById('indexWorkflowSection');
  const mode=document.getElementById('indexMode');
  const csvField=document.getElementById('indexCsvField');
  if(!section||!mode||!csvField)return;
  const f=library.scripts.find(x=>x.name===script.value);
  const supportsBuild=!!f?.supports_build_index_only;
  const supportsUse=!!f?.supports_use_index;
  const supportsAny=supportsBuild||supportsUse;
  section.classList.toggle('hidden',!supportsAny);
  [...mode.options].forEach(o=>{
    if(o.value==='build')o.disabled=!supportsBuild;
    if(o.value==='use')o.disabled=!supportsUse;
  });
  if(!supportsAny||mode.selectedOptions[0]?.disabled)mode.value='normal';
  csvField.classList.toggle('hidden',mode.value==='normal');
}

function indexModeLabel(value){
  if(value==='build')return 'Build match index only';
  if(value==='use')return 'Run from saved match index';
  return 'Normal run';
}

function showLiveConfirm(p){
  pendingLivePayload=p;
  const t=taskMetaForScript(p.script);
  modalTask.textContent=`${t.title} — ${t.subtitle}`;
  modalExcel.textContent=p.excel||'—';
  modalRows.textContent=p.max_rows||'0';
  modalStatusFilter.textContent=p.status_filter||'—';
  modalIndexMode.textContent=indexModeLabel(p.index_mode);
  const showIndexCsv=!!p.index_csv&&p.index_mode!=='normal';
  modalIndexCsvRow.classList.toggle('hidden',!showIndexCsv);
  modalIndexCsv.textContent=p.index_csv||'-';
  liveConfirmOverlay.classList.remove('hidden');
}

function closeLiveConfirm(){
  pendingLivePayload=null;
  liveConfirmOverlay.classList.add('hidden');
}

async function confirmLiveStart(){
  const p=pendingLivePayload;
  closeLiveConfirm();
  if(p)await runPayload(p);
}

let library={scripts:[],excels:[]},followLog=true,managerClosing=false,pollTimer=null,rawOnly=false,visibleLogOffset=0,lastServerLogLength=0;

function esc(s){return(s||'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
async function api(p,o={}){let r=await fetch(p,o),t=await r.text(),d;try{d=JSON.parse(t)}catch{d={ok:false,error:t}}if(!r.ok||d.ok===false)throw new Error(d.error||d.message||'Request failed');return d}

async function refreshAll(){
  library=await api('/api/list');
  taskConfigs=library.task_configs||[];
  const scripts=dashboardScripts();
  let ss=document.getElementById('script'),es=document.getElementById('excel'),os=ss.value,oe=es.value;
  ss.innerHTML=scripts.map(f=>`<option>${esc(f.name)}</option>`).join('');
  es.innerHTML=library.excels.map(f=>`<option>${esc(f.name)}</option>`).join('');
  if([...ss.options].some(o=>o.value===os))ss.value=os;
  else if(ss.options.length)ss.selectedIndex=0;
  if([...es.options].some(o=>o.value===oe))es.value=oe;
  scriptCount.textContent='Functions: '+scripts.length;
  excelCount.textContent='Excels: '+library.excels.length;
  libraryList.innerHTML='<b>Functions</b>'+scripts.map(f=>{let t=taskMetaForScript(f.name);return `<div class="file-row"><span>${esc(t.title)} <span class="muted">— ${esc(t.subtitle)}</span></span><span class="muted">${esc(f.modified)}</span></div>`}).join('')+'<br><b>Excels</b>'+library.excels.map(f=>`<div class="file-row"><span>${esc(f.name)}</span><span class="muted">${esc(f.modified)}</span></div>`).join('');
  renderTaskCards(ss.value);
  showScriptInfo();
  syncLiveSwitch();
  syncIndexWorkflow();
}

function showScriptInfo(){
  let n=script.value,f=library.scripts.find(x=>x.name===n),t=taskMetaForScript(n),s=[];
  if(f?.supports_stop_file)s.push('safe stop');
  if(f?.supports_log_dir)s.push('log dir');
  if(f?.supports_max_load_more)s.push('max load-more');
  if(f?.supports_build_index_only||f?.supports_use_index)s.push('match index');
  scriptDesc.innerHTML=`<b>${esc(t.title)} — ${esc(t.subtitle)}</b><br>${esc(t.desc)}`+(s.length?'<br><br><b>Supports:</b> '+esc(s.join(', ')):'');
  renderTaskCards(n);
  syncIndexWorkflow();
}

async function openChrome(){try{let d=await api('/api/open-chrome',{method:'POST'});append('[manager] '+d.message);if(d.profile)append('[manager] Chrome profile: '+d.profile)}catch(e){alert(e.message)}}
async function shutdownManager(){if(!confirm('Close the local manager?'))return;managerClosing=true;if(pollTimer)clearTimeout(pollTimer);statusBox.textContent='Status: manager closing';consoleMode.textContent='Closing';append('[manager] Closing manager...');try{let d=await api('/api/shutdown',{method:'POST'});append('[manager] '+d.message)}catch(e){if((e.message||'').includes('script is running')){managerClosing=false;consoleMode.textContent='Running';alert(e.message);poll()}else{append('[manager] Manager is closing.')}}}

async function startRun(){
  managerClosing=false;
  let p={script:script.value,excel:excel.value,max_rows:maxRows.value,max_load_more:maxLoadMore.value,status_filter:statusFilter.value,live:live.checked,index_mode:indexMode?.value||'normal',index_csv:indexCsv?.value||''};
  if(!p.script||!p.excel)return alert('Select a function and Excel.');
  if(p.live&&p.index_mode==='build')return alert('Build match index only does not save changes. Switch Live mode off.');
  if(p.live){showLiveConfirm(p);return}
  await runPayload(p);
}

async function runPayload(p){
  visibleLogOffset=0;
  lastServerLogLength=0;
  log.textContent='';
  updateDashboard([], {status:'starting', live:p.live, script:p.script, excel:p.excel});
  consoleMode.textContent='Running';
  try{await api('/api/start',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(p)});poll()}catch(e){consoleMode.textContent='Ready';alert(e.message)}
}

async function stopRun(){try{let d=await api('/api/stop',{method:'POST'});append('[manager] '+d.message)}catch(e){alert(e.message)}}

function logAtBottom(l){return l.scrollHeight-l.scrollTop-l.clientHeight<30}
function setFollowFromScroll(){let l=log;followLog=logAtBottom(l);let cb=document.getElementById('followLog');if(cb)cb.checked=followLog}
function scrollLogToBottom(){log.scrollTop=log.scrollHeight;followLog=true;let cb=document.getElementById('followLog');if(cb)cb.checked=true}
function append(x){let stick=followLog||logAtBottom(log);log.textContent+=(log.textContent?'\n':'')+x;if(stick)scrollLogToBottom()}
function clearLog(){visibleLogOffset=Math.max(lastServerLogLength,log.textContent?log.textContent.split('\n').length:0);log.textContent='';scrollLogToBottom()}

function classifyResult(text){
  let t=(text||'').toLowerCase();

  // Do not treat phrases like "errors 0" as an error.
  let explicitZeroErrors = /\berrors?\s*[:=]?\s*0\b/.test(t);
  let hasRealError = (
    t.includes('traceback') ||
    t.includes('exception') ||
    t.includes('edit/save error') ||
    /\berror\b/.test(t) ||
    /\bfailed\b/.test(t)
  ) && !explicitZeroErrors;

  if(t.includes('not found'))return 'notfound';
  if(hasRealError)return 'error';

  // Dry-run outcomes should be their own category, not errors.
  if(t.includes('would update') || t.includes('would add'))return 'would';
  if(t.includes('dry run') || t.includes('would '))return 'dry';

  if(t.includes('already complete') || t.includes('already had') || t.includes('already has'))return 'complete';
  if(t.includes('updated') || t.includes('saved') || t.includes('completed'))return 'complete';

  return 'info';
}

function actionFromLine(line){
  let l=line||'';
  if(/Starting run/i.test(l))return 'Starting script';
  if(/Backup created/i.test(l))return 'Creating Excel backup';
  if(/Company exact match selected/i.test(l))return 'Opening employer/company profile';
  if(/partial match selected/i.test(l))return 'Opening close company match';
  if(/Clicked Load More/i.test(l))return 'Loading more results';
  if(/Current .*tags|Current employer industries|Web current tags/i.test(l))return 'Reading current website tags';
  if(/Missing .*yes|Missing .*Data|missing tags/i.test(l))return 'Checking missing tags';
  if(/would add|would update|dry run/i.test(l))return 'Dry run check';
  if(/updated and saved|Save|saved/i.test(l))return 'Saving changes';
  if(/Excel updated/i.test(l))return 'Updating Excel';
  if(/Manual-review/i.test(l))return 'Writing manual review log';
  if(/Run complete/i.test(l))return 'Run complete';
  if(/Stop requested/i.test(l))return 'Stopping safely';
  return '';
}

function parseProgress(lines, d){
  let state={
    selected:0, processed:0, completed:0, notfound:0, errors:0, would:0, dry:0,
    currentRow:'—', currentCompany:'—', currentAction:'Waiting', lastResult:'—',
    recent:[], mode:d?.live?'LIVE':'DRY RUN',
    summary:'Start a run to see progress.'
  };

  for(let line of lines||[]){
    let m=line.match(/Rows selected this run:\s*(\d+)/i);
    if(m)state.selected=parseInt(m[1],10);

    let r=line.match(/Excel row\s+([^:]+):\s*(.*)$/i);
    if(r){
      state.currentRow='Excel row '+r[1].trim();
      state.currentCompany=(r[2]||'').trim()||'—';
      state.currentAction='Working on row';
    }

    let action=actionFromLine(line);
    if(action)state.currentAction=action;

    let res=line.match(/^Result:\s*(.*)$/i);
    if(res){
      let txt=res[1].trim();
      state.processed += 1;
      state.lastResult=txt || '—';
      let kind=classifyResult(txt);

      if(kind==='complete')state.completed += 1;
      else if(kind==='would')state.would += 1;
      else if(kind==='notfound')state.notfound += 1;
      else if(kind==='error')state.errors += 1;
      else if(kind==='dry')state.dry += 1;

      let company=state.currentCompany||'';
      let row=state.currentRow||'';
      state.recent.unshift({row, company, result:txt, kind});
    }

    if(/Traceback \(most recent call last\):/i.test(line)){
      state.errors += 1;
      state.recent.unshift({row:state.currentRow, company:state.currentCompany, result:'Python traceback occurred', kind:'error'});
      state.currentAction='Error / traceback';
    }
  }

  // Some older scripts print final counts. Use them if visible and better than parsed count.
  for(let line of lines||[]){
    let p=line.match(/Rows processed:\s*(\d+)/i);
    if(p)state.processed=Math.max(state.processed, parseInt(p[1],10));
  }

  if(!state.selected && d?.command){
    let i=d.command.indexOf('--max-rows');
    if(i>=0 && d.command[i+1] && /^\d+$/.test(d.command[i+1]))state.selected=parseInt(d.command[i+1],10);
  }

  if((d?.status==='completed'||d?.status==='failed') && state.currentAction!=='Error / traceback')state.currentAction=d.status==='completed'?'Finished':'Failed';
  if(d?.status==='running' && state.currentAction==='Waiting')state.currentAction='Running';
  if(d?.status==='idle')state.currentAction='Waiting';

  // Show only the 2 most recent row results horizontally.
  state.recent=state.recent.slice(0,2);

  let pct=0;
  if(state.selected>0)pct=Math.min(100, Math.round((state.processed/state.selected)*100));
  else if(d?.status==='completed')pct=100;
  state.percent=pct;

  state.summary = d?.status==='running'
    ? `${state.processed} of ${state.selected||'?'} rows processed`
    : d?.status==='completed'
      ? `Run complete. ${state.processed} rows processed.`
      : d?.status==='failed'
        ? `Run failed. Check errors or raw log.`
        : 'Start a run to see progress.';

  return state;
}

function badgeClass(kind){
  if(kind==='complete')return 'result-badge result-ok';
  if(kind==='would')return 'result-badge result-dry';
  if(kind==='dry')return 'result-badge result-dry';
  if(kind==='notfound')return 'result-badge result-warn';
  if(kind==='error')return 'result-badge result-bad';
  return 'result-badge';
}

function resultLabel(kind){
  if(kind==='complete')return 'COMPLETED';
  if(kind==='would')return 'WOULD UPDATE';
  if(kind==='dry')return 'DRY RUN';
  if(kind==='notfound')return 'NOT FOUND';
  if(kind==='error')return 'ERROR';
  return 'INFO';
}

function renderActivity(items, emptyText){
  if(!items||!items.length)return `<div class="small">${esc(emptyText)}</div>`;
  return items.map(item=>`<div class="activity-row"><div><b>${esc(item.row||'')}</b>${item.company?'<br><span class="muted">'+esc(item.company)+'</span>':''}<br>${esc(item.result||'')}</div><span class="${badgeClass(item.kind)}">${resultLabel(item.kind)}</span></div>`).join('');
}

function updateDashboard(lines, d){
  let p=parseProgress(lines||[], d||{});
  progressBar.style.width=p.percent+'%';
  progressText.textContent=`${p.percent}%`;
  mSelected.textContent=p.selected||0;
  mProcessed.textContent=p.processed||0;
  mOk.textContent=(p.completed||0)+(p.would?` / ${p.would} would update`:'');
  mNotFound.textContent=p.notfound||0;
  mErrors.textContent=p.errors||0;
  currentRow.textContent=p.currentRow;
  currentCompany.textContent=p.currentCompany;
  currentAction.textContent=p.currentAction;
  lastResult.textContent=p.lastResult;
  dashSummary.textContent=p.summary;
  modePill.textContent=(d?.live?'LIVE':'DRY RUN')+' • '+(d?.status||'idle');
  recentResults.innerHTML=renderActivity(p.recent,'No row results yet.');
}

function showDashboardView(){
  rawOnly=false;
  document.querySelector('.dashboard').classList.remove('hidden');
  document.querySelector('.console').classList.add('compact');
  document.querySelector('.console').classList.remove('raw-focus');
  tabDashboard.classList.add('active');
  tabRaw.classList.remove('active');
}
function showRawOnly(){
  rawOnly=true;
  document.querySelector('.dashboard').classList.add('hidden');
  document.querySelector('.console').classList.remove('compact');
  document.querySelector('.console').classList.add('raw-focus');
  tabDashboard.classList.remove('active');
  tabRaw.classList.add('active');
}

async function poll(){
  if(managerClosing)return;
  try{
    let d=await api('/api/status');
    runStatus.textContent='Status: '+d.status;
    consoleMode.textContent=d.status==='running'?'Running':d.status==='idle'?'Ready':d.status;
    let parts=['Status: '+d.status];
    if(d.returncode!==null&&d.returncode!==undefined)parts.push('Return: '+d.returncode);
    if(d.started_at)parts.push('Started: '+d.started_at);
    statusBox.textContent=parts.join(' | ');
    cmdBox.textContent=d.command_pretty||'No command running';
    let lines=d.log_lines||[];
    lastServerLogLength=lines.length;
    if(visibleLogOffset>lines.length)visibleLogOffset=0;
    updateDashboard(lines,d);
    let stick=followLog||logAtBottom(log);
    log.textContent=lines.slice(visibleLogOffset).join('\n');
    if(stick)scrollLogToBottom()
  }catch(e){
    if(!managerClosing)append('[manager] poll error: '+e.message)
  }
  if(!managerClosing)pollTimer=setTimeout(poll,1000)
}
refreshAll();poll();syncLiveSwitch();
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!liveConfirmOverlay.classList.contains('hidden'))closeLiveConfirm()});
</script>
</body>
</html>'''


class Handler(BaseHTTPRequestHandler):
    def send_json(self, data, status=200):
        b = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def send_html(self):
        b = PAGE.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def read_json(self):
        n = int(self.headers.get("Content-Length", "0") or "0")
        return json.loads(self.rfile.read(n).decode("utf-8") or "{}")

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/":
            return self.send_html()
        if path == "/api/list":
            return self.send_json({"ok": True, "scripts": files(SCRIPT_DIR, (".py",)), "excels": files(EXCEL_DIR, (".xlsx", ".xlsm", ".xls")), "task_configs": task_configs()})
        if path == "/api/status":
            current_script_running()
            with LOCK:
                data = {k: v for k, v in STATE.items() if k != "process"}
                data["command_pretty"] = " ".join(f'\"{c}\"' if " " in c else c for c in data.get("command", []))
                data["log_lines"] = data.get("log_lines", [])[-3000:]
                data["ok"] = True
            return self.send_json(data)
        return self.send_json({"ok": False, "error": "Not found"}, 404)

    def do_POST(self):
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/api/start":
                return self.send_json(start_run(self.read_json()))
            if parsed.path == "/api/stop":
                return self.send_json(stop_run())
            if parsed.path == "/api/open-chrome":
                return self.send_json(open_chrome())
            if parsed.path == "/api/shutdown":
                if current_script_running():
                    raise ValueError("A script is running. Stop it before closing the manager.")
                threading.Thread(target=shutdown_manager, args=(self.server,), daemon=True).start()
                return self.send_json({"ok": True, "message": "Manager closing."})
            return self.send_json({"ok": False, "error": "Not found"}, 404)
        except Exception as e:
            return self.send_json({"ok": False, "error": str(e)}, 400)

    def log_message(self, fmt, *args):
        return


class ReusableThreadingHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True


def safe_print(*args):
    try:
        if getattr(sys, "stdout", None):
            print(*args)
    except Exception:
        pass


def open_dashboard(url: str):
    try:
        webbrowser.open(url)
    except Exception:
        pass


def manager_already_running(url: str) -> bool:
    try:
        with urlopen(f"{url}/api/status", timeout=0.75) as response:
            if response.status != 200:
                return False
            data = json.loads(response.read().decode("utf-8") or "{}")
            return data.get("ok") is True and "status" in data
    except (OSError, URLError, ValueError, json.JSONDecodeError):
        return False



def wait_until_manager_ready(url: str, timeout_seconds: float = 10.0) -> bool:
    """
    Wait until the local manager server is actually responding before opening Chrome.

    This prevents the dashboard tab from loading too early and showing a browser
    connection error.
    """
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        if manager_already_running(url):
            return True
        time.sleep(0.15)
    return False


def launch_automation_chrome_after_server_ready(url: str, include_dashboard: bool = True):
    """
    Background startup helper:
    1. wait for the local manager server to respond
    2. explicitly launch Automation Chrome with the automation profile
    3. pass both the 12twenty URL and the manager URL into that same Chrome profile
    """
    wait_until_manager_ready(url, timeout_seconds=10.0)
    try:
        open_chrome(url if include_dashboard else None)
        safe_print(
            f"Automation Chrome opened on port {DEBUG_PORT} "
            f"{'with 12twenty and manager tabs.' if include_dashboard else 'with 12twenty tab.'}"
        )
    except Exception as e:
        safe_print(f"Could not open Automation Chrome: {e}")
        if include_dashboard:
            safe_print("Falling back to default browser for dashboard.")
            open_dashboard(url)

def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Run the local 12twenty Automation Manager dashboard.")
    parser.add_argument("--host", default=HOST, help=f"Host to bind. Default: {HOST}")
    parser.add_argument("--port", type=int, default=PORT, help=f"Port to bind. Default: {PORT}")
    parser.add_argument("--no-open", action="store_true", help="Start the server without opening the dashboard.")
    parser.add_argument("--open-chrome", action="store_true", help="Open Automation Chrome when the manager starts.")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    url = f"http://{args.host}:{args.port}"

    if manager_already_running(url):
        safe_print("12twenty Automation Manager is already running.")
        safe_print("Opening in Automation Chrome:", url)
        if not args.no_open:
            try:
                open_chrome(url)
            except Exception as e:
                safe_print(f"Could not open Automation Chrome: {e}")
                safe_print("Falling back to default browser for dashboard.")
                open_dashboard(url)
        return

    safe_print("=" * 72)
    safe_print("12twenty Automation Manager")
    safe_print("Open:", url)
    safe_print("This local server closes when this process exits.")
    safe_print("=" * 72)

    server = ReusableThreadingHTTPServer((args.host, args.port), Handler)

    # V8 startup flow:
    # - Bind/start the local server first.
    # - Then open Automation Chrome explicitly with BOTH URLs in the automation profile:
    #     1) 12twenty
    #     2) manager dashboard
    # This avoids webbrowser.open(), which sends the manager to the normal Chrome profile.
    if not args.no_open:
        threading.Thread(
            target=launch_automation_chrome_after_server_ready,
            args=(url, True),
            daemon=True,
        ).start()
    elif args.open_chrome:
        threading.Thread(
            target=launch_automation_chrome_after_server_ready,
            args=(url, False),
            daemon=True,
        ).start()

    server.serve_forever()

if __name__ == "__main__":
    main()
