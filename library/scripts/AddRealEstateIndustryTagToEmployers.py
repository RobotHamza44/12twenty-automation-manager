"""
12twenty Real Estate Industry Automation - Task 4 V2 Exact Industry Field

This script works on employer/company profiles that need the high-level
Industry tag: Real Estate.

What it does:
1. Reads one Excel file with:
   - Employer Name
   - Industry
   - Status

2. For each selected row:
   - searches the employer
   - opens the employer profile
   - clicks Options / three-dot menu
   - clicks Edit
   - adds the Industry tag "Real Estate" if missing
   - saves and updates Excel in live mode

Default mode is DRY RUN.
Add --live only when ready to actually save changes.
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import shutil
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional
from urllib.parse import urlsplit

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


BASE_URL = os.environ.get("TWELVETWENTY_BASE_URL", "https://your-school.admin.12twenty.com").rstrip("/")
TWELVETWENTY_HOST = urlsplit(BASE_URL).netloc
TWELVETWENTY_HOME_URL = f"{BASE_URL}/Companies#/Companies"


def get_or_create_12twenty_page(context):
    """
    V5 one-window support.

    The manager can now be open in the same automation Chrome window as 12twenty:
      Tab 1: http://127.0.0.1:8765
      Tab 2: https://your-school.admin.12twenty.com/...

    Older scripts used context.pages[0], which could accidentally select the
    manager tab. This helper always prefers a tab whose URL contains the
    12twenty host. If none exists, it opens a new 12twenty tab.
    """
    for candidate in context.pages:
        try:
            if TWELVETWENTY_HOST in (candidate.url or ""):
                # Do not bring the 12twenty tab to the front.
                # This lets the dashboard remain visible while the automation
                # controls 12twenty in the background tab.
                return candidate
        except Exception:
            continue

    page = context.new_page()
    page.goto(TWELVETWENTY_HOME_URL)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=15000)
    except Exception:
        pass
    return page


from AddStudentGroupPastDataTagsToJobListings import (
    EditSaveError,
    NotFoundError,
    clean_text,
    click_first_visible,
    find_and_click_company,
    maybe_wait,
    normalize_key,
)


REAL_ESTATE_INDUSTRY_TAG = "Real Estate"


def has_exact_tag(current_text: str, tag: str) -> bool:
    target = normalize_key(tag)
    parts = [clean_text(p) for p in re.split(r"[\n,;]+", clean_text(current_text))]
    return any(normalize_key(part) == target for part in parts if part)


def find_main_header_columns(ws, args) -> Dict[str, int]:
    headers = [clean_text(cell.value) for cell in ws[1]]

    def find_col(header_name: str, required: bool = True) -> Optional[int]:
        for i, header in enumerate(headers, start=1):
            if header.casefold() == header_name.casefold():
                return i
        if required:
            raise ValueError(f"Missing required header: {header_name}\nFound headers: {headers}")
        return None

    cols = {
        "company": find_col(args.company_col),
        "industry": find_col(args.industry_col, required=False),
        "status": find_col(args.status_col, required=False),
        "automation_notes": find_col(args.automation_notes_col, required=False),
        "last_attempt": find_col(args.last_attempt_col, required=False),
    }

    if cols["status"] is None:
        cols["status"] = ws.max_column + 1
        ws.cell(row=1, column=cols["status"]).value = args.status_col

    return cols


def ensure_optional_columns(ws, cols: Dict[str, int], args) -> Dict[str, int]:
    if cols.get("automation_notes") is None:
        cols["automation_notes"] = ws.max_column + 1
        ws.cell(row=1, column=cols["automation_notes"]).value = args.automation_notes_col

    if cols.get("last_attempt") is None:
        cols["last_attempt"] = ws.max_column + 1
        ws.cell(row=1, column=cols["last_attempt"]).value = args.last_attempt_col

    return cols


def load_rows(ws, cols: Dict[str, int], args) -> List[dict]:
    rows = []
    status_filter = clean_text(args.status_filter)

    for row_num in range(2, ws.max_row + 1):
        company = clean_text(ws.cell(row=row_num, column=cols["company"]).value)
        status = clean_text(ws.cell(row=row_num, column=cols["status"]).value)

        if not company:
            continue

        if status_filter.casefold() != "all" and status.casefold() != status_filter.casefold():
            continue

        industry = ""
        if cols.get("industry"):
            industry = clean_text(ws.cell(row=row_num, column=cols["industry"]).value)

        rows.append({
            "excel_row_number": row_num,
            "company": company,
            "industry_from_excel": industry,
            "status_before": status,
        })

    if args.max_rows and args.max_rows > 0:
        rows = rows[:args.max_rows]

    return rows


def save_workbook_or_stop(wb, excel_path: Path):
    try:
        wb.save(excel_path)
    except PermissionError:
        print("\nERROR: Could not save the Excel file.")
        print("Close the workbook in Excel, then run the script again.")
        raise


def update_excel_row(wb, ws, excel_path: Path, cols: Dict[str, int], row_num: int, new_status: Optional[str], note: str):
    if new_status is not None:
        ws.cell(row=row_num, column=cols["status"]).value = new_status

    ws.cell(row=row_num, column=cols["automation_notes"]).value = note[:32000]
    ws.cell(row=row_num, column=cols["last_attempt"]).value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    save_workbook_or_stop(wb, excel_path)


def safe_stop_requested(stop_file: Path) -> bool:
    try:
        return stop_file.exists()
    except Exception:
        return False


def click_company_edit(page):
    """
    Open the employer edit page from the company profile.

    Confirmed recording flow:
      #company-profile-page tt-company-header button > span  -> Options
      #company-profile-page tt-company-header li:nth-of-type(4) > a -> Edit
    """
    try:
        page.locator("#company-profile-page").wait_for(state="visible", timeout=20000)
    except PlaywrightTimeoutError:
        raise EditSaveError("Could not find employer profile page before clicking Options/Edit")

    option_candidates = [
        page.locator("#company-profile-page tt-company-header tt-action-dropdown button"),
        page.locator("#company-profile-page tt-action-dropdown button"),
        page.locator("#company-profile-page tt-entity-detail-header tt-action-dropdown button"),
        page.get_by_role("button", name=re.compile(r"Options|More|Menu", re.I)),
        page.locator('button[aria-label*="Options" i]'),
        page.locator("tt-company-header button").last,
    ]

    last_error = None
    opened_menu = False
    for candidate in option_candidates:
        try:
            count = candidate.count()
        except Exception as e:
            last_error = e
            continue

        for i in range(min(count, 3)):
            option_button = candidate.nth(i)
            try:
                if not option_button.is_visible(timeout=1000):
                    continue
                option_button.click(timeout=10000)
                maybe_wait(page, 0.6)
                opened_menu = True
                break
            except Exception as e:
                last_error = e
                try:
                    option_button.click(timeout=10000, force=True)
                    maybe_wait(page, 0.6)
                    opened_menu = True
                    break
                except Exception as force_error:
                    last_error = force_error

        if opened_menu:
            break

    if not opened_menu:
        raise EditSaveError(f"Could not find/click employer Options menu. Last error: {repr(last_error)}")

    edit_candidates = [
        page.locator("#company-profile-page tt-company-header li a").filter(has_text=re.compile(r"^\s*Edit\s*$", re.I)),
        page.locator("#company-profile-page tt-action-dropdown li a").filter(has_text=re.compile(r"^\s*Edit\s*$", re.I)),
        page.locator("#company-profile-page a").filter(has_text=re.compile(r"^\s*Edit\s*$", re.I)),
        page.locator("tt-company-header a").filter(has_text=re.compile(r"^\s*Edit\s*$", re.I)),
        page.get_by_role("link", name=re.compile(r"^\s*Edit\s*$", re.I)),
        page.get_by_text("Edit", exact=True),
    ]

    last_error = None
    for candidate in edit_candidates:
        try:
            count = candidate.count()
        except Exception as e:
            last_error = e
            continue

        for i in range(min(count, 5)):
            edit_link = candidate.nth(i)
            try:
                if not edit_link.is_visible(timeout=1000):
                    continue
                edit_link.click(timeout=10000)
                maybe_wait(page, 2.0)
                page.locator("#company-edit-page, form").first.wait_for(state="visible", timeout=15000)
                if page.locator("#company-edit-page").count() > 0 or "edit" in page.url.casefold():
                    return
            except Exception as e:
                last_error = e

    raise EditSaveError(f"Could not click employer Edit menu item. Last error: {repr(last_error)}")


def mark_company_industry_field(page) -> bool:
    """
    Mark the employer edit page's PRIMARY Industry multiselect.

    V2 fix:
    The page can contain both:
      - Industry *
      - Secondary Industry

    Older logic searched broadly for any field containing "Industry", which meant
    it could sometimes pick Secondary Industry. This version first looks for the
    exact field label "Industry *" / "Industry" and rejects any label containing
    "Secondary".
    """
    try:
        return bool(page.evaluate(
            r"""() => {
                const root = document.querySelector('#company-edit-page form')
                  || document.querySelector('#company-edit-page')
                  || document.body;

                const MARK = 'data-automation-company-industry-field';

                function clean(s) {
                    return (s || '').replace(/\s+/g, ' ').trim();
                }

                function labelTextIsPrimaryIndustry(text) {
                    const t = clean(text).replace(/\s*\*\s*$/, '').trim().toLowerCase();
                    return t === 'industry';
                }

                function labelTextIsSecondaryIndustry(text) {
                    return /\bsecondary\s+industr(?:y|ies)\b/i.test(clean(text));
                }

                function hasDropdown(node) {
                    return !!(
                        node &&
                        node.querySelector &&
                        node.querySelector('button') &&
                        (
                            node.querySelector('ul') ||
                            node.querySelector('li.multiselect-item input') ||
                            node.querySelector('li.filter input')
                        )
                    );
                }

                function mark(node) {
                    if (!node) return false;
                    root.querySelectorAll('[' + MARK + ']').forEach(el => {
                        el.removeAttribute(MARK);
                    });
                    node.setAttribute(MARK, 'real-estate');
                    return true;
                }

                // 1) Strongest match: find a visible field label whose own text is
                // exactly "Industry *" or "Industry", then climb to the nearest
                // ancestor containing the multiselect dropdown button.
                const fieldLabels = Array.from(root.querySelectorAll('label'))
                    .filter(label => {
                        const text = clean(label.innerText || label.textContent || '');
                        if (!text) return false;
                        if (labelTextIsSecondaryIndustry(text)) return false;
                        if (!labelTextIsPrimaryIndustry(text)) return false;

                        // Ignore checkbox option labels inside dropdown menus.
                        if (label.closest('ul') || label.querySelector('input[type="checkbox"]')) {
                            return false;
                        }

                        return true;
                    });

                for (const label of fieldLabels) {
                    let node = label;
                    for (let i = 0; i < 8 && node && node !== document.body; i++, node = node.parentElement) {
                        if (hasDropdown(node)) {
                            return mark(node);
                        }
                    }
                }

                // 2) Recording-based fallback from the DevTools trace.
                // Confirmed selector:
                // #company-edit-page > form > div:nth-child(5) > div > div
                const recorded = root.querySelector(':scope > div:nth-child(5) > div > div')
                  || document.querySelector('#company-edit-page form > div:nth-child(5) > div > div');

                if (hasDropdown(recorded)) {
                    const parentText = clean((recorded.parentElement || recorded).innerText);
                    if (!labelTextIsSecondaryIndustry(parentText)) {
                        return mark(recorded);
                    }
                }

                // 3) Last-resort broad search, but explicitly reject anything that
                // looks like Secondary Industry.
                const candidates = [];
                const divs = Array.from(root.querySelectorAll('div'));
                for (const div of divs) {
                    const text = clean(div.innerText || '');
                    if (!/\bIndustr(?:y|ies)\b/i.test(text)) continue;
                    if (labelTextIsSecondaryIndustry(text)) continue;
                    if (!hasDropdown(div)) continue;

                    // Prefer containers that contain an exact "Industry *" label.
                    const labels = Array.from(div.querySelectorAll('label'))
                        .map(label => clean(label.innerText || label.textContent || ''))
                        .filter(Boolean);

                    const hasExactIndustryLabel = labels.some(labelTextIsPrimaryIndustry);
                    const hasSecondaryLabel = labels.some(labelTextIsSecondaryIndustry);
                    if (hasSecondaryLabel) continue;

                    candidates.push({
                        node: div,
                        hasExactIndustryLabel,
                        buttonCount: div.querySelectorAll('button').length,
                        inputCount: div.querySelectorAll('input').length,
                        textLength: text.length
                    });
                }

                candidates.sort((a, b) => {
                    if (a.hasExactIndustryLabel !== b.hasExactIndustryLabel) {
                        return a.hasExactIndustryLabel ? -1 : 1;
                    }
                    if (a.buttonCount !== b.buttonCount) return a.buttonCount - b.buttonCount;
                    if (a.inputCount !== b.inputCount) return a.inputCount - b.inputCount;
                    return a.textLength - b.textLength;
                });

                if (candidates.length) {
                    return mark(candidates[0].node);
                }

                return false;
            }"""
        ))
    except Exception:
        return False


def get_company_industry_field(page):
    try:
        page.locator("#company-edit-page").wait_for(state="visible", timeout=20000)
    except PlaywrightTimeoutError:
        pass

    marked = mark_company_industry_field(page)
    if marked:
        field = page.locator('[data-automation-company-industry-field="real-estate"]').first
        try:
            field.wait_for(state="visible", timeout=5000)
            return field
        except Exception:
            pass

    fallback = page.locator("#company-edit-page form > div:nth-child(5) > div > div").first
    try:
        fallback.wait_for(state="visible", timeout=5000)
        return fallback
    except Exception:
        pass

    raise EditSaveError("Could not find the Industry field on the employer edit page")


def get_current_industries_on_edit_page(page) -> str:
    field = get_company_industry_field(page)
    button = field.locator("button").first
    button.wait_for(state="visible", timeout=20000)
    return clean_text(button.inner_text(timeout=10000))


def open_industry_dropdown_and_filter_real_estate(page):
    field = get_company_industry_field(page)
    button = field.locator("button").first
    button.wait_for(state="visible", timeout=20000)
    button.click()
    maybe_wait(page, 1.0)

    filter_input = field.locator("li.multiselect-item input").first
    try:
        filter_input.wait_for(state="visible", timeout=10000)
    except PlaywrightTimeoutError:
        filter_input = field.locator("li.filter input").first
        try:
            filter_input.wait_for(state="visible", timeout=5000)
        except PlaywrightTimeoutError:
            filter_input = page.get_by_label("Filter options").first
            filter_input.wait_for(state="visible", timeout=10000)

    filter_input.fill("real")
    maybe_wait(page, 1.0)


def select_real_estate_industry(page):
    field = get_company_industry_field(page)

    clicked = field.evaluate(
        r"""(root) => {
            const clean = (s) => (s || '').trim().replace(/\s+/g, ' ');
            const labels = Array.from(root.querySelectorAll('label.checkbox, label'));
            const label = labels.find((el) => clean(el.textContent).toLowerCase() === 'real estate');
            if (!label) return false;

            label.scrollIntoView({ block: 'center', inline: 'nearest' });

            const input = label.querySelector('input[type="checkbox"][name="multiselect"], input[type="checkbox"]');
            if (input && input.checked) return true;

            label.click();

            if (input && !input.checked) {
                input.click();
                input.checked = true;
                input.dispatchEvent(new Event('input', { bubbles: true }));
                input.dispatchEvent(new Event('change', { bubbles: true }));
            }

            return !input || input.checked;
        }"""
    )

    if clicked:
        return

    exact_label_re = re.compile(r"^\s*Real\s+Estate\s*$", re.I)
    label = field.locator("label.checkbox").filter(has_text=exact_label_re)
    if label.count() == 0:
        label = field.locator("label").filter(has_text=exact_label_re)

    if label.count() > 0:
        try:
            label.first.click(timeout=1000, force=True)
            return
        except Exception:
            pass

    raise EditSaveError('Could not find the exact Industry option "Real Estate"')


def click_company_save(page):
    save_candidates = [
        page.locator("#company-edit-page div.header button.btn-school").filter(has_text=re.compile(r"^\s*(Save|Update)\s*$", re.I)),
        page.locator("#company-edit-page button.btn-school").filter(has_text=re.compile(r"^\s*(Save|Update)\s*$", re.I)),
        page.get_by_role("button", name=re.compile(r"^\s*(Save|Update)\s*$", re.I)),
        page.locator("#company-edit-page button[tt-click='save()']"),
        page.locator("#company-edit-page button[type='submit']"),
        page.locator("#company-edit-page div.header button.btn-school"),
    ]

    last_error = None
    for candidate in save_candidates:
        try:
            count = candidate.count()
        except Exception as e:
            last_error = e
            continue

        for i in range(min(count, 3)):
            button = candidate.nth(i)
            try:
                if not button.is_visible(timeout=1000):
                    continue
                button.click(timeout=10000)
                maybe_wait(page, 3.0)
                return
            except Exception as e:
                last_error = e
                try:
                    button.click(timeout=10000, force=True)
                    maybe_wait(page, 3.0)
                    return
                except Exception as force_error:
                    last_error = force_error

    raise EditSaveError(f"Could not find/click employer Save button. Last error: {repr(last_error)}")


def process_one_row(page, row: dict, live: bool) -> dict:
    result = build_base_result(row, live)

    find_and_click_company(page, row["company"])
    profile_url = page.url
    result["profile_url"] = profile_url

    click_company_edit(page)

    current_industries = get_current_industries_on_edit_page(page)
    missing = not has_exact_tag(current_industries, REAL_ESTATE_INDUSTRY_TAG)

    result["web_current_industries"] = current_industries
    result["missing_industry"] = REAL_ESTATE_INDUSTRY_TAG if missing else ""

    print(f"Current employer industries: {current_industries or '(blank)'}")
    print(f"Missing Real Estate: {'yes' if missing else 'no'}")

    if not missing:
        result["result_status"] = "already had Real Estate industry"
        result["excel_status_after"] = "Completed" if live else row.get("status_before", "")
        return result

    if not live:
        result["result_status"] = "dry run - would add Real Estate industry"
        result["excel_status_after"] = row.get("status_before", "")
        return result

    open_industry_dropdown_and_filter_real_estate(page)
    select_real_estate_industry(page)
    maybe_wait(page, 0.5)
    click_company_save(page)

    result["result_status"] = "updated and saved"
    result["excel_status_after"] = "Completed"
    return result


def build_base_result(row: dict, live: bool) -> dict:
    return {
        "excel_row_number": row.get("excel_row_number", ""),
        "company": row.get("company", ""),
        "industry_from_excel": row.get("industry_from_excel", ""),
        "industry_to_add": REAL_ESTATE_INDUSTRY_TAG,
        "mode": "LIVE" if live else "DRY_RUN",
        "profile_url": "",
        "web_current_industries": "",
        "missing_industry": "",
        "result_status": "",
        "excel_status_after": "",
        "error": "",
    }


def write_csv_log(rows: List[dict], output_dir: Path, prefix: str = "real_estate_employers_task4_log") -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = output_dir / f"{prefix}_{timestamp}.csv"

    fieldnames = [
        "excel_row_number",
        "company",
        "industry_from_excel",
        "industry_to_add",
        "mode",
        "profile_url",
        "web_current_industries",
        "missing_industry",
        "result_status",
        "excel_status_after",
        "error",
    ]

    with log_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in fieldnames})

    return log_path


def write_manual_review_txt(rows: List[dict], output_dir: Path, prefix: str = "real_estate_employers_task4_manual_review") -> Optional[Path]:
    manual = []
    for row in rows:
        status = clean_text(row.get("result_status", "")).casefold()
        error = clean_text(row.get("error", ""))
        needs_review = status.startswith("not found") or status.startswith("error") or bool(error)
        if needs_review:
            manual.append(row)

    if not manual:
        return None

    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    txt_path = output_dir / f"{prefix}_{timestamp}.txt"

    with txt_path.open("w", encoding="utf-8") as f:
        f.write("12twenty employers needing manual review - Task 4 Real Estate Industry run\n")
        f.write("=" * 80 + "\n\n")

        for row in manual:
            f.write(f"Excel row: {row.get('excel_row_number', '')}\n")
            f.write(f"Employer: {row.get('company', '')}\n")
            f.write(f"Industry from Excel: {row.get('industry_from_excel', '')}\n")
            f.write(f"Result: {row.get('result_status', '')}\n")
            f.write(f"Profile URL: {row.get('profile_url', '')}\n")
            if row.get("error"):
                f.write(f"Error: {row.get('error')}\n")
            f.write("-" * 80 + "\n\n")

    return txt_path


def parse_args():
    app_dir = Path(__file__).resolve().parents[2]
    default_excel = str(app_dir / "library" / "excels" / "Sample - Real Estate Employers.xlsx")
    default_log_dir = str(app_dir / "run_logs")

    parser = argparse.ArgumentParser(
        description='Add the 12twenty Industry tag "Real Estate" to matching employer profiles.'
    )
    parser.add_argument("--excel", default=default_excel, help="Path to the Task 4 Excel file.")
    parser.add_argument("--sheet", default=None, help="Excel sheet name. Default: first sheet.")
    parser.add_argument("--company-col", default="Employer Name", help="Employer/company column header. Default: Employer Name")
    parser.add_argument("--industry-col", default="Industry", help="Excel industry column header. Default: Industry")
    parser.add_argument("--status-col", default="Status", help="Status column header. Default: Status")
    parser.add_argument("--automation-notes-col", default="Automation Notes", help="Automation output notes column to add/use in live mode.")
    parser.add_argument("--last-attempt-col", default="Last Automation Attempt", help="Timestamp column to add/use in live mode.")
    parser.add_argument("--status-filter", default="Not Completed", help="Only process this Status. Use 'all' to process all rows.")
    parser.add_argument("--max-rows", type=int, default=5, help="How many rows to process. Default: 5. Use 0 for all matching rows.")
    parser.add_argument("--max-load-more", type=int, default=0, help="Accepted for dashboard compatibility; not used by employer profiles.")
    parser.add_argument("--live", action="store_true", help="Actually add Real Estate, save on 12twenty, and update Excel.")
    parser.add_argument("--no-update-excel", action="store_true", help="Do not update Excel even in live mode; only write logs.")
    parser.add_argument("--cdp-url", default="http://localhost:9222", help="Chrome remote debugging URL.")
    parser.add_argument("--log-dir", default=default_log_dir, help="Folder where CSV/TXT logs will be saved.")
    parser.add_argument("--stop-file", default=str(app_dir / "stop" / "12twenty_stop_requested.txt"), help="Create this file to safely stop after the current row.")
    return parser.parse_args()


def main():
    args = parse_args()
    excel_path = Path(args.excel).expanduser()
    log_dir = Path(args.log_dir).expanduser()
    stop_file = Path(args.stop_file).expanduser()

    if not excel_path.exists():
        raise FileNotFoundError(f"Task 4 Excel file not found: {excel_path}")

    update_excel = bool(args.live and not args.no_update_excel)

    wb = load_workbook(excel_path)
    ws = wb[args.sheet] if args.sheet else wb[wb.sheetnames[0]]

    cols = find_main_header_columns(ws, args)

    if update_excel:
        cols = ensure_optional_columns(ws, cols, args)

        backup_dir = excel_path.parent / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        backup_path = backup_dir / (
            excel_path.stem + "_BACKUP_BEFORE_TASK4_" + datetime.now().strftime("%Y%m%d_%H%M%S") + excel_path.suffix
        )
        shutil.copy2(excel_path, backup_path)
        print(f"Backup created: {backup_path}")
        save_workbook_or_stop(wb, excel_path)

    rows = load_rows(ws, cols, args)

    mode = "LIVE - WILL SAVE 12TWENTY CHANGES" if args.live else "DRY RUN - WILL NOT SAVE 12TWENTY CHANGES"
    excel_mode = "Excel updates ON" if update_excel else "Excel updates OFF"

    print("=" * 80)
    print("12twenty Real Estate Employer Industry Automation - Task 4")
    print(f"Mode: {mode}")
    print(f"{excel_mode}")
    print(f"Excel file: {excel_path}")
    print(f"Status filter: {args.status_filter}")
    print(f"Rows selected this run: {len(rows)}")
    print(f"Industry tag to add: {REAL_ESTATE_INDUSTRY_TAG}")
    print("=" * 80)

    if not rows:
        print("No rows selected. Nothing to do.")
        return

    results = []

    with sync_playwright() as p:
        try:
            browser = p.chromium.connect_over_cdp(args.cdp_url)
        except Exception as e:
            print("\nCould not connect to Chrome.")
            print("Make sure Chrome is open with remote debugging first:")
            print(r'start "" "%ProgramFiles%\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="%USERPROFILE%\chrome-automation-profile"')
            raise e

        context = browser.contexts[0] if browser.contexts else browser.new_context()
        page = get_or_create_12twenty_page(context)
        page.set_default_timeout(20000)

        for row in rows:
            if safe_stop_requested(stop_file):
                print("Stopping before starting the next row. Excel/logs will be saved normally.")
                break

            company = row.get("company", "")
            excel_row_number = row.get("excel_row_number", "")

            print("\n" + "-" * 80)
            print(f"Excel row {excel_row_number}: {company}")
            print(f"Industry from Excel: {row.get('industry_from_excel', '') or '(blank)'}")

            try:
                result = process_one_row(page, row, live=args.live)
            except NotFoundError as e:
                result = build_base_result(row, args.live)
                result["result_status"] = f"not found - {e}"
                result["excel_status_after"] = "NOT FOUND" if args.live else row.get("status_before", "")
                result["error"] = repr(e)
            except Exception as e:
                result = build_base_result(row, args.live)
                result["result_status"] = f"error - {e}"
                result["excel_status_after"] = row.get("status_before", "")
                result["error"] = repr(e)

            results.append(result)
            print(f"Result: {result.get('result_status', '')}")

            if update_excel:
                status_after = result.get("excel_status_after", "")
                new_status = status_after if status_after else None
                update_excel_row(
                    wb,
                    ws,
                    excel_path,
                    cols,
                    row["excel_row_number"],
                    new_status,
                    result.get("result_status", ""),
                )
                print(f"Excel updated: Status={new_status or '(unchanged)'}")

            time.sleep(0.5)

    csv_path = write_csv_log(results, log_dir)
    txt_path = write_manual_review_txt(results, log_dir)

    print("\n" + "=" * 80)
    print("Run complete.")
    print(f"Rows processed: {len(results)}")
    print(f"Full CSV log saved to: {csv_path}")
    if txt_path:
        print(f"Manual-review TXT saved to: {txt_path}")
    else:
        print("No manual-review TXT needed.")
    print("=" * 80)


if __name__ == "__main__":
    main()
