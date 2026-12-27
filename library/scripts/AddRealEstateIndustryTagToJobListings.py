"""
12twenty Real Estate Industry Automation - Task 3

This script works on job listings that need the high-level Industry tag:
Real Estate.

What it does:
1. Reads one Excel file with:
   - Employer
   - Job Title
   - Application Begins On
   - Application Deadline
   - Status

2. For each selected row:
   - searches the employer
   - opens OCI and Job Listings
   - finds matching job postings by exact job title and visible date
   - clicks Load More when needed
   - opens each matching posting
   - opens Edit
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
    click_edit,
    click_load_more_once,
    click_save,
    find_and_click_company,
    has_visible_load_more,
    make_absolute_url,
    maybe_wait,
    normalize_key,
    open_oci_job_listings,
)


REAL_ESTATE_INDUSTRY_TAG = "Real Estate"


def unique_preserve_order(items: List[str]) -> List[str]:
    out = []
    for item in items:
        if item and item not in out:
            out.append(item)
    return out


def date_keys_from_text(value) -> List[str]:
    """
    Extract MM/DD/YYYY dates from text as YYYY-MM-DD.
    The Task 3 workbook stores dates like: 02/01/2024, 4:15PM EST.
    """
    text = clean_text(value)
    keys = []
    for month, day, year in re.findall(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", text):
        key = f"{int(year):04d}-{int(month):02d}-{int(day):02d}"
        if key not in keys:
            keys.append(key)
    return keys


def expected_date_keys_for_row(row: dict) -> List[str]:
    return unique_preserve_order(
        date_keys_from_text(row.get("application_begins_on", ""))
        + date_keys_from_text(row.get("application_deadline", ""))
    )


def get_job_card_text_for_anchor(anchor) -> str:
    """
    Return the smallest useful job-listing row/card text for a posting link.
    This lets us match the visible title plus the visible application date.
    """
    try:
        return clean_text(anchor.evaluate(
            r"""(el) => {
                const title = (el.innerText || '').trim().replace(/\s+/g, ' ');
                const dateRe = /\d{1,2}\/\d{1,2}\/\d{4}/;

                function clean(s) {
                    return (s || '').trim().replace(/\s+/g, ' ');
                }

                function titleCount(text) {
                    if (!title) return 0;
                    let count = 0;
                    let pos = 0;
                    while (true) {
                        const idx = text.indexOf(title, pos);
                        if (idx === -1) break;
                        count++;
                        pos = idx + title.length;
                    }
                    return count;
                }

                const row = el.closest('tr');
                if (row) {
                    const rowText = clean(row.innerText || '');
                    if (rowText && rowText.includes(title)) return rowText;
                }

                let candidates = [];
                let node = el;
                for (let i = 0; i < 12 && node; i++, node = node.parentElement) {
                    const text = clean(node.innerText || '');
                    if (!text || !text.includes(title)) continue;
                    candidates.push({
                        text,
                        length: text.length,
                        titleCount: titleCount(text),
                        dateCount: (text.match(dateRe) || []).length
                    });
                }

                let good = candidates
                    .filter(c => c.titleCount === 1)
                    .sort((a, b) => {
                        if (a.dateCount !== b.dateCount) return b.dateCount - a.dateCount;
                        return a.length - b.length;
                    });

                if (good.length) return good[0].text;

                candidates.sort((a, b) => a.length - b.length);
                if (candidates.length) return candidates[0].text;

                return title;
            }"""
        ))
    except Exception:
        return ""


def card_matches_expected_date(card_text: str, expected_date_keys: List[str]) -> bool:
    if not expected_date_keys:
        return True
    card_date_keys = date_keys_from_text(card_text)
    if not card_date_keys:
        return False
    return bool(set(card_date_keys).intersection(expected_date_keys))


def detail_page_matches_expected_date(page, expected_date_keys: List[str]) -> bool:
    if not expected_date_keys:
        return True
    try:
        body_text = clean_text(page.locator("body").inner_text(timeout=10000))
    except Exception:
        return False
    detail_date_keys = date_keys_from_text(body_text)
    if not detail_date_keys:
        return False
    return bool(set(detail_date_keys).intersection(expected_date_keys))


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
        "job": find_col(args.job_col),
        "application_begins_on": find_col(args.application_begins_col, required=False),
        "application_deadline": find_col(args.application_deadline_col, required=False),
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
        job_title = clean_text(ws.cell(row=row_num, column=cols["job"]).value)
        status = clean_text(ws.cell(row=row_num, column=cols["status"]).value)

        if not company or not job_title:
            continue

        if status_filter.casefold() != "all" and status.casefold() != status_filter.casefold():
            continue

        begins = ""
        deadline = ""
        industry = ""
        if cols.get("application_begins_on"):
            begins = clean_text(ws.cell(row=row_num, column=cols["application_begins_on"]).value)
        if cols.get("application_deadline"):
            deadline = clean_text(ws.cell(row=row_num, column=cols["application_deadline"]).value)
        if cols.get("industry"):
            industry = clean_text(ws.cell(row=row_num, column=cols["industry"]).value)

        rows.append({
            "excel_row_number": row_num,
            "company": company,
            "job_title": job_title,
            "industry_from_excel": industry,
            "application_begins_on": begins,
            "application_deadline": deadline,
            "status_before": status,
            "expected_date_keys": ", ".join(unique_preserve_order(date_keys_from_text(begins) + date_keys_from_text(deadline))),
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


def count_visible_job_links(page) -> int:
    try:
        anchors = page.locator("#jobPostingsContent a")
        count = anchors.count()
    except Exception:
        return 0

    visible_count = 0
    for i in range(count):
        try:
            a = anchors.nth(i)
            text = clean_text(a.inner_text(timeout=1000))
            href = a.get_attribute("href", timeout=1000) or ""
            if a.is_visible(timeout=500) and text and "jobPostings" in href:
                visible_count += 1
        except Exception:
            continue
    return visible_count


def collect_visible_matching_job_links_only(page, row: dict) -> List[dict]:
    job_title = row["job_title"]
    target_norm = normalize_key(job_title)
    expected_dates = expected_date_keys_for_row(row)

    try:
        page.locator("#jobPostingsContent").wait_for(state="visible", timeout=20000)
    except PlaywrightTimeoutError:
        pass

    anchors = page.locator("#jobPostingsContent a")
    count = anchors.count()

    matches = []
    seen = set()

    for i in range(count):
        a = anchors.nth(i)
        try:
            text = clean_text(a.inner_text(timeout=3000))
            href = a.get_attribute("href", timeout=3000)
            visible = a.is_visible(timeout=1000)
        except Exception:
            continue

        if not visible or not text or not href or "jobPostings" not in href:
            continue

        if normalize_key(text) != target_norm:
            continue

        href = make_absolute_url(href)
        key = (href, normalize_key(text))
        if key in seen:
            continue
        seen.add(key)

        card_text = get_job_card_text_for_anchor(a)
        card_date_keys = date_keys_from_text(card_text)
        date_matched_in_card = card_matches_expected_date(card_text, expected_dates)

        if expected_dates and card_date_keys and not date_matched_in_card:
            continue

        matches.append({
            "text": text,
            "href": href,
            "card_text": card_text,
            "card_date_keys": ", ".join(card_date_keys),
            "date_matched_in_card": date_matched_in_card,
            "date_verification_needed": bool(expected_dates and not card_date_keys),
        })

    matches.sort(key=lambda m: 0 if m.get("date_matched_in_card") else 1)
    return matches


def collect_matching_job_links(page, row: dict, max_load_more: int = 2) -> tuple[List[dict], dict]:
    load_more_info = {
        "load_more_clicks": 0,
        "load_more_available_after_found": False,
        "load_more_warning": "",
    }

    matches = collect_visible_matching_job_links_only(page, row)
    found_at_least_once = bool(matches)

    while load_more_info["load_more_clicks"] < max_load_more:
        if not has_visible_load_more(page):
            break

        if found_at_least_once:
            print(
                f"Clicked Load More ({load_more_info['load_more_clicks'] + 1}/{max_load_more}) "
                "to check for hidden duplicate matches."
            )
        else:
            print(
                f"Clicked Load More ({load_more_info['load_more_clicks'] + 1}/{max_load_more}) "
                "because no job match was visible."
            )

        clicked = click_load_more_once(page)
        if not clicked:
            break

        load_more_info["load_more_clicks"] += 1
        matches = collect_visible_matching_job_links_only(page, row)
        if matches:
            found_at_least_once = True

    matches = collect_visible_matching_job_links_only(page, row)

    if matches:
        if has_visible_load_more(page):
            load_more_info["load_more_available_after_found"] = True
            load_more_info["load_more_warning"] = (
                "POSSIBLE HIDDEN DUPLICATES: matching job title/date was found, "
                "but a Load More button was still visible after max Load More clicks. "
                "Increase --max-load-more if you want to check more hidden postings."
            )
        return matches, load_more_info

    if has_visible_load_more(page):
        load_more_info["load_more_warning"] = (
            "Load More is still visible, but max Load More clicks was reached before finding this job."
        )

    raise NotFoundError(
        f"Job listing not found after checking visible listings and clicking Load More "
        f"{load_more_info['load_more_clicks']} time(s): {row['job_title']}"
    )


def mark_industry_field(page) -> bool:
    """
    Mark the Industry dynamic-attribute dropdown so Playwright can target it.
    The fallback nth-child selector comes from the supplied DevTools recording.
    """
    try:
        return bool(page.evaluate(
            r"""() => {
                const root = document.querySelector('#edit-job-posting-page') || document.body;
                root.querySelectorAll('[data-automation-industry-field]').forEach(el => {
                    el.removeAttribute('data-automation-industry-field');
                });

                const candidates = [];
                const buttons = Array.from(root.querySelectorAll('button'));
                for (const button of buttons) {
                    let node = button.parentElement;
                    for (let depth = 0; node && depth < 10; depth++, node = node.parentElement) {
                        const text = (node.innerText || '').replace(/\s+/g, ' ').trim();
                        const hasIndustryLabel = /\bIndustr(?:y|ies)\b/i.test(text);
                        const hasDropdownBits = node.querySelector('ul') || node.querySelector('li.filter input');
                        if (hasIndustryLabel && hasDropdownBits) {
                            candidates.push({
                                node,
                                buttonCount: node.querySelectorAll('button').length,
                                textLength: text.length,
                                depth
                            });
                            break;
                        }
                    }
                }

                candidates.sort((a, b) => {
                    if (a.buttonCount !== b.buttonCount) return a.buttonCount - b.buttonCount;
                    if (a.textLength !== b.textLength) return a.textLength - b.textLength;
                    return a.depth - b.depth;
                });

                if (candidates.length) {
                    candidates[0].node.setAttribute('data-automation-industry-field', 'real-estate');
                    return true;
                }
                return false;
            }"""
        ))
    except Exception:
        return False


def get_industry_field(page):
    marked = mark_industry_field(page)
    if marked:
        field = page.locator('[data-automation-industry-field="real-estate"]').first
        try:
            field.wait_for(state="visible", timeout=5000)
            return field
        except Exception:
            pass

    fallback = page.locator(
        "#edit-job-posting-page "
        "tt-dynamic-attribute-group-inputs:first-of-type "
        "section > div:nth-child(2) > div > div:nth-child(6) > div > div > div"
    ).first

    try:
        fallback.wait_for(state="visible", timeout=5000)
        return fallback
    except Exception:
        pass

    raise EditSaveError("Could not find the Industry field on the job edit page")


def get_current_industries_on_edit_page(page) -> str:
    field = get_industry_field(page)
    button = field.locator("button").first
    button.wait_for(state="visible", timeout=20000)
    return clean_text(button.inner_text(timeout=10000))


def open_industry_dropdown_and_filter_real_estate(page):
    field = get_industry_field(page)
    button = field.locator("button").first
    button.wait_for(state="visible", timeout=20000)
    button.click()
    maybe_wait(page, 1.0)

    filter_input = field.locator("li.filter input").first
    try:
        filter_input.wait_for(state="visible", timeout=10000)
    except PlaywrightTimeoutError:
        filter_input = page.get_by_label("Filter options").first
        filter_input.wait_for(state="visible", timeout=10000)

    filter_input.fill("Real")
    maybe_wait(page, 1.0)


def select_real_estate_industry(page):
    field = get_industry_field(page)
    exact_label_re = re.compile(r"^\s*Real\s+Estate\s*$", re.I)

    checkbox = field.get_by_label(exact_label_re)
    if checkbox.count() > 0:
        try:
            checkbox.first.check(force=True, timeout=5000)
            return
        except Exception:
            pass

    label = field.locator("label").filter(has_text=exact_label_re)
    if label.count() > 0:
        input_box = label.first.locator("input[type='checkbox']")
        if input_box.count() > 0:
            input_box.first.check(force=True, timeout=5000)
            return

        click_first_visible(label, REAL_ESTATE_INDUSTRY_TAG, timeout_ms=10000)
        return

    raise EditSaveError('Could not find the exact Industry option "Real Estate"')


def process_matching_listing(page, row: dict, match: dict, live: bool, duplicate_number: int, total_duplicates: int) -> dict:
    detail = {
        "duplicate_number": duplicate_number,
        "total_duplicates": total_duplicates,
        "href": match.get("href", ""),
        "matched_text": match.get("text", ""),
        "card_date_keys": match.get("card_date_keys", ""),
        "date_matched_in_card": match.get("date_matched_in_card", False),
        "detail_date_verified": "",
        "web_current_industries": "",
        "missing_industry": "",
        "status": "",
        "error": "",
    }

    try:
        page.goto(make_absolute_url(match["href"]))
        maybe_wait(page, 2.0)

        if not match.get("date_matched_in_card"):
            detail_date_ok = detail_page_matches_expected_date(page, expected_date_keys_for_row(row))
            detail["detail_date_verified"] = detail_date_ok
            if not detail_date_ok:
                detail["status"] = "skipped - title matched but date did not verify"
                return detail
        else:
            detail["detail_date_verified"] = True

        click_edit(page)

        current_industries = get_current_industries_on_edit_page(page)
        missing = not has_exact_tag(current_industries, REAL_ESTATE_INDUSTRY_TAG)

        detail["web_current_industries"] = current_industries
        detail["missing_industry"] = REAL_ESTATE_INDUSTRY_TAG if missing else ""

        print(f"  Match {duplicate_number}/{total_duplicates}")
        print(f"    Current industries: {current_industries or '(blank)'}")
        print(f"    Missing Real Estate: {'yes' if missing else 'no'}")

        if not missing:
            detail["status"] = "already had Real Estate industry"
            return detail

        if not live:
            detail["status"] = "dry run - would add Real Estate industry"
            return detail

        open_industry_dropdown_and_filter_real_estate(page)
        select_real_estate_industry(page)
        maybe_wait(page, 0.5)
        click_save(page)

        detail["status"] = "updated and saved"
        return detail

    except Exception as e:
        detail["status"] = "error on listing"
        detail["error"] = repr(e)
        return detail


def build_base_result(row: dict, live: bool) -> dict:
    return {
        "excel_row_number": row.get("excel_row_number", ""),
        "company": row.get("company", ""),
        "job_title": row.get("job_title", ""),
        "industry_from_excel": row.get("industry_from_excel", ""),
        "application_begins_on": row.get("application_begins_on", ""),
        "application_deadline": row.get("application_deadline", ""),
        "expected_date_keys": row.get("expected_date_keys", ""),
        "industry_to_add": REAL_ESTATE_INDUSTRY_TAG,
        "mode": "LIVE" if live else "DRY_RUN",
        "matches_found": "",
        "load_more_clicks": "",
        "load_more_warning": "",
        "listings_updated": "",
        "listings_already_complete": "",
        "listings_with_errors": "",
        "listing_details": "",
        "result_status": "",
        "excel_status_after": "",
        "error": "",
    }


def process_one_row_on_current_company(page, row: dict, live: bool, max_load_more: int = 2) -> dict:
    result = build_base_result(row, live)
    matches, load_more_info = collect_matching_job_links(page, row, max_load_more=max_load_more)

    result["load_more_clicks"] = load_more_info.get("load_more_clicks", 0)
    result["load_more_warning"] = load_more_info.get("load_more_warning", "")

    if result["load_more_warning"]:
        print("WARNING: " + result["load_more_warning"])

    print(f"Matching job listings found: {len(matches)}")

    details = []
    updated = 0
    already_complete = 0
    errors = 0
    would_update = 0
    date_skips = 0

    for idx, match in enumerate(matches, start=1):
        detail = process_matching_listing(
            page=page,
            row=row,
            match=match,
            live=live,
            duplicate_number=idx,
            total_duplicates=len(matches),
        )
        details.append(detail)
        status = detail.get("status", "")

        if status == "updated and saved":
            updated += 1
        elif status == "already had Real Estate industry":
            already_complete += 1
        elif status == "dry run - would add Real Estate industry":
            would_update += 1
        elif status.startswith("skipped - title matched but date did not verify"):
            date_skips += 1
        elif "error" in status:
            errors += 1

    completed_count = updated + already_complete

    result["matches_found"] = len(matches)
    result["listings_updated"] = updated
    result["listings_already_complete"] = already_complete
    result["listings_with_errors"] = errors

    summary_bits = []
    for d in details:
        summary_bits.append(
            f"#{d['duplicate_number']}/{d['total_duplicates']} "
            f"{d.get('status', '')}; "
            f"missing=[{d.get('missing_industry', '')}]; "
            f"card_dates=[{d.get('card_date_keys', '')}]; "
            f"detail_date_verified={d.get('detail_date_verified', '')}; "
            f"url={d.get('href', '')}; "
            f"error={d.get('error', '')}"
        )
    result["listing_details"] = " || ".join(summary_bits)

    if live:
        if completed_count > 0 and errors == 0:
            result["result_status"] = (
                f"completed - matches found {len(matches)}, updated {updated}, "
                f"already complete {already_complete}, date skips {date_skips}, errors {errors}"
            )
            result["excel_status_after"] = "Completed"
        else:
            result["result_status"] = (
                f"error - no listing completed; matches found {len(matches)}, "
                f"updated {updated}, already complete {already_complete}, "
                f"date skips {date_skips}, errors {errors}"
            )
            result["excel_status_after"] = row.get("status_before", "")
    else:
        result["result_status"] = (
            f"dry run - matches found {len(matches)}, would update {would_update}, "
            f"already complete {already_complete}, date skips {date_skips}, errors {errors}"
        )
        result["excel_status_after"] = row.get("status_before", "")

    return result


def process_one_row(page, row: dict, live: bool, max_load_more: int = 2) -> dict:
    find_and_click_company(page, row["company"])
    open_oci_job_listings(page)
    return process_one_row_on_current_company(page, row, live=live, max_load_more=max_load_more)


def write_csv_log(rows: List[dict], output_dir: Path, prefix: str = "real_estate_industry_task3_log") -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = output_dir / f"{prefix}_{timestamp}.csv"

    fieldnames = [
        "excel_row_number",
        "company",
        "job_title",
        "industry_from_excel",
        "application_begins_on",
        "application_deadline",
        "expected_date_keys",
        "industry_to_add",
        "mode",
        "matches_found",
        "load_more_clicks",
        "load_more_warning",
        "listings_updated",
        "listings_already_complete",
        "listings_with_errors",
        "result_status",
        "excel_status_after",
        "error",
        "listing_details",
    ]

    with log_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in fieldnames})

    return log_path


def write_manual_review_txt(rows: List[dict], output_dir: Path, prefix: str = "real_estate_industry_task3_manual_review") -> Optional[Path]:
    manual = []
    for row in rows:
        status = clean_text(row.get("result_status", "")).casefold()
        error = clean_text(row.get("error", ""))
        load_more_warning = clean_text(row.get("load_more_warning", ""))

        try:
            listing_error_count = int(row.get("listings_with_errors") or 0)
        except Exception:
            listing_error_count = 0

        needs_review = (
            status.startswith("not found")
            or status.startswith("error")
            or bool(error)
            or listing_error_count > 0
            or bool(load_more_warning)
            or "date skips" in status and not status.startswith("completed")
        )

        if needs_review:
            manual.append(row)

    if not manual:
        return None

    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    txt_path = output_dir / f"{prefix}_{timestamp}.txt"

    with txt_path.open("w", encoding="utf-8") as f:
        f.write("12twenty job listings needing manual review - Task 3 Real Estate Industry run\n")
        f.write("=" * 80 + "\n\n")

        for row in manual:
            f.write(f"Excel row: {row.get('excel_row_number', '')}\n")
            f.write(f"Employer: {row.get('company', '')}\n")
            f.write(f"Job Title: {row.get('job_title', '')}\n")
            f.write(f"Industry from Excel: {row.get('industry_from_excel', '')}\n")
            f.write(f"Application Begins On: {row.get('application_begins_on', '')}\n")
            f.write(f"Application Deadline: {row.get('application_deadline', '')}\n")
            f.write(f"Result: {row.get('result_status', '')}\n")
            f.write(f"Matches Found: {row.get('matches_found', '')}\n")
            f.write(f"Load More Clicks: {row.get('load_more_clicks', '')}\n")
            if row.get("load_more_warning"):
                f.write(f"Load More Warning: {row.get('load_more_warning')}\n")
            f.write(f"Listing Details: {row.get('listing_details', '')}\n")
            if row.get("error"):
                f.write(f"Error: {row.get('error')}\n")
            f.write("-" * 80 + "\n\n")

    return txt_path


def parse_args():
    app_dir = Path(__file__).resolve().parents[2]
    default_excel = str(app_dir / "library" / "excels" / "Sample - Real Estate Postings.xlsx")
    default_log_dir = str(app_dir / "run_logs")

    parser = argparse.ArgumentParser(
        description='Add the 12twenty Industry tag "Real Estate" to matching job listings.'
    )
    parser.add_argument("--excel", default=default_excel, help="Path to the Task 3 Excel file.")
    parser.add_argument("--sheet", default=None, help="Excel sheet name. Default: first sheet.")
    parser.add_argument("--company-col", default="Employer", help="Employer/company column header. Default: Employer")
    parser.add_argument("--job-col", default="Job Title", help="Job title column header. Default: Job Title")
    parser.add_argument("--industry-col", default="Industry", help="Excel industry column header. Default: Industry")
    parser.add_argument("--application-begins-col", default="Application Begins On", help="Application begins date column header.")
    parser.add_argument("--application-deadline-col", default="Application Deadline", help="Application deadline date column header.")
    parser.add_argument("--status-col", default="Status", help="Status column header. Default: Status")
    parser.add_argument("--automation-notes-col", default="Automation Notes", help="Automation output notes column to add/use in live mode.")
    parser.add_argument("--last-attempt-col", default="Last Automation Attempt", help="Timestamp column to add/use in live mode.")
    parser.add_argument("--status-filter", default="Not Completed", help="Only process this Status. Use 'all' to process all rows.")
    parser.add_argument("--max-rows", type=int, default=5, help="How many rows to process. Default: 5. Use 0 for all matching rows.")
    parser.add_argument("--max-load-more", type=int, default=2, help="Click Load More this many times while searching/checking listings. Default: 2.")
    parser.add_argument("--live", action="store_true", help="Actually add Real Estate, save on 12twenty, and update Excel.")
    parser.add_argument("--no-update-excel", action="store_true", help="Do not update Excel even in live mode; only write logs.")
    parser.add_argument("--cdp-url", default="http://localhost:9222", help="Chrome remote debugging URL.")
    parser.add_argument("--log-dir", default=default_log_dir, help="Folder where CSV/TXT logs will be saved.")
    parser.add_argument("--stop-file", default=str(Path.home() / "Desktop" / "12twenty_stop_requested.txt"), help="Create this file to safely stop after the current row.")
    parser.add_argument("--no-reuse-company", action="store_true", help="Search the company for every row instead of reusing consecutive same-company pages.")
    return parser.parse_args()


def main():
    args = parse_args()
    excel_path = Path(args.excel).expanduser()
    log_dir = Path(args.log_dir).expanduser()
    stop_file = Path(args.stop_file).expanduser()

    if not excel_path.exists():
        raise FileNotFoundError(f"Task 3 Excel file not found: {excel_path}")

    update_excel = bool(args.live and not args.no_update_excel)

    wb = load_workbook(excel_path)
    ws = wb[args.sheet] if args.sheet else wb[wb.sheetnames[0]]

    cols = find_main_header_columns(ws, args)

    if update_excel:
        cols = ensure_optional_columns(ws, cols, args)

        backup_dir = excel_path.parent / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        backup_path = backup_dir / (
            excel_path.stem + "_BACKUP_BEFORE_TASK3_" + datetime.now().strftime("%Y%m%d_%H%M%S") + excel_path.suffix
        )
        shutil.copy2(excel_path, backup_path)
        print(f"Backup created: {backup_path}")
        save_workbook_or_stop(wb, excel_path)

    rows = load_rows(ws, cols, args)

    mode = "LIVE - WILL SAVE 12TWENTY CHANGES" if args.live else "DRY RUN - WILL NOT SAVE 12TWENTY CHANGES"
    excel_mode = "Excel updates ON" if update_excel else "Excel updates OFF"

    print("=" * 80)
    print("12twenty Real Estate Industry Automation - Task 3")
    print(f"Mode: {mode}")
    print(f"{excel_mode}")
    print(f"Excel file: {excel_path}")
    print(f"Status filter: {args.status_filter}")
    print(f"Rows selected this run: {len(rows)}")
    print(f"Max Load More clicks: {args.max_load_more}")
    print(f"Same-company reuse: {'OFF' if args.no_reuse_company else 'ON'}")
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

        current_company_key = None
        current_company_profile_url = ""

        for row in rows:
            if safe_stop_requested(stop_file):
                print("Stopping before starting the next row. Excel/logs will be saved normally.")
                break

            excel_row_number = row.get("excel_row_number", "")
            company = row.get("company", "")
            job_title = row.get("job_title", "")

            print("\n" + "-" * 80)
            print(f"Excel row {excel_row_number}: {company} | {job_title}")
            print(f"Industry from Excel: {row.get('industry_from_excel', '') or '(blank)'}")
            print(f"Application Begins On: {row.get('application_begins_on', '') or '(blank)'}")
            print(f"Application Deadline: {row.get('application_deadline', '') or '(blank)'}")
            print(f"Expected date keys: {row.get('expected_date_keys', '') or '(none)'}")

            try:
                if args.no_reuse_company:
                    result = process_one_row(page, row, live=args.live, max_load_more=args.max_load_more)
                else:
                    row_company_key = normalize_key(company)

                    if row_company_key != current_company_key or not current_company_profile_url:
                        print(f"Company changed/new company. Searching once: {company}")
                        find_and_click_company(page, company)
                        current_company_profile_url = page.url
                        current_company_key = row_company_key
                    else:
                        print(f"Reusing same company without searching again: {company}")

                    page.goto(current_company_profile_url)
                    maybe_wait(page, 1.5)
                    open_oci_job_listings(page)

                    result = process_one_row_on_current_company(
                        page,
                        row,
                        live=args.live,
                        max_load_more=args.max_load_more,
                    )

            except NotFoundError as e:
                result = build_base_result(row, args.live)
                result["result_status"] = f"not found - {e}"
                result["excel_status_after"] = "NOT FOUND" if args.live else row.get("status_before", "")
                result["error"] = repr(e)
                current_company_key = None
                current_company_profile_url = ""
            except Exception as e:
                result = build_base_result(row, args.live)
                result["result_status"] = f"error - {e}"
                result["excel_status_after"] = row.get("status_before", "")
                result["error"] = repr(e)
                current_company_key = None
                current_company_profile_url = ""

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
