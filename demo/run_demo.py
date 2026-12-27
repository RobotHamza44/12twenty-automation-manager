"""
Run the dashboard against a made-up careers site. No 12twenty account is needed.

    python demo/run_demo.py

This resets the sample workbooks, starts the demo site and the dashboard, and opens
both in a separate Chromium window. Close the window or press Ctrl+C to stop.
"""
import argparse
import os
import shutil
import subprocess
import sys
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SITE_PORT = 8770
SITE_URL = f"http://127.0.0.1:{SITE_PORT}"
PROFILE = ROOT / ".demo-profile"

# The scripts and dashboard read this address, so nothing can reach the real site.
os.environ["TWELVETWENTY_BASE_URL"] = SITE_URL
sys.path[:0] = [str(ROOT), str(ROOT / "demo")]

import app  # noqa: E402
from demo_site import make_server  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402
from sample_data import write_sheets  # noqa: E402


def main():
    parser = argparse.ArgumentParser(description="Run the dashboard with made-up data.")
    parser.add_argument("--headless", action="store_true", help="Run Chromium without a window.")
    parser.add_argument("--no-sandbox", action="store_true", help="Needed only inside some Linux containers.")
    args = parser.parse_args()

    with sync_playwright() as playwright:
        chromium = playwright.chromium.executable_path
    if not Path(chromium).exists():
        raise SystemExit("Chromium is missing. Run: python -m playwright install chromium")

    write_sheets()
    shutil.rmtree(PROFILE, ignore_errors=True)
    site = make_server(SITE_PORT)
    threading.Thread(target=site.serve_forever, daemon=True).start()
    threading.Thread(target=app.main, args=(["--no-open"],), daemon=True).start()
    dashboard = f"http://{app.HOST}:{app.PORT}"
    if not app.wait_until_manager_ready(dashboard):
        raise SystemExit(f"The dashboard did not start on {dashboard}")

    command = [chromium, f"--remote-debugging-port={app.DEBUG_PORT}", f"--user-data-dir={PROFILE}",
               "--no-first-run", "--no-default-browser-check"]
    pages = [app.TWELVETWENTY_URL, dashboard]
    if args.headless:
        command.append("--headless=new")
        pages = pages[:1]  # headless Chromium accepts only one starting page
    if args.no_sandbox:
        command.append("--no-sandbox")
    browser = subprocess.Popen(command + pages)
    print(f"Dashboard: {dashboard}\nDemo site: {SITE_URL}")
    try:
        browser.wait()
    except KeyboardInterrupt:
        browser.terminate()


if __name__ == "__main__":
    main()
