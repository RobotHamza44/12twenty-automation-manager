"""
Update approved Job Functions on closed 12twenty job postings.

The script reads Company Name, Job Title, Final Function, and Status from Excel.
It searches the employer, opens OCI and Job Listings, finds every exact-title
posting, and only considers listings carrying the exact Application Closed badge.

Safety rules:
- Dry run is the default and never changes 12twenty or Excel.
- Live mode creates an Excel backup before making changes.
- Company and Job Title matching are exact after punctuation/case normalization.
- Excel duplicate Company + Job Title rows with different Final Function values
  are marked NOT FOUND and are never opened on 12twenty.
- When duplicate rows agree, every exact closed listing is updated; open listings
  with the same title are skipped.
- The full listing area must be scanned within --max-load-more before any matching
  listing is edited, so hidden duplicates are not silently missed.
- Direct /edit navigation is tried first, with the visible Edit button as fallback.
- A safe-stop file is checked between Excel rows.

In live mode, a successful/already-correct row becomes Completed. Conflicts,
missing records, no eligible closed listings, and incomplete duplicate scans become
NOT FOUND. Browser/edit/save errors remain Not Completed for a later retry.
"""

from __future__ import annotations

import argparse
import copy
import csv
import os
import re
import shutil
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional
from urllib.parse import urljoin, urlsplit

from openpyxl import load_workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


BASE_URL = os.environ.get("TWELVETWENTY_BASE_URL", "https://your-school.admin.12twenty.com").rstrip("/")
COMPANIES_URL = f"{BASE_URL}/Companies#/Companies"
TWELVETWENTY_HOST = urlsplit(BASE_URL).netloc

WEBSITE_FUNCTIONS = [
    "Accounting",
    "Administrative Services",
    "Artificial Intelligence & Machine Learning",
    "Business Operations/Logistics/Procurement/Supply Chain",
    "Communications & Public Relations",
    "Consulting/Corporate Strategy",
    "Customer Success/Client Services",
    "Data Analytics",
    "Finance",
    "General Management",
    "Human Resources",
    "IT",
    "Law/Legal Service",
    "Leadership Development/Rotational Program",
    "Marketing",
    "Other",
    "Product Management",
    "Project Management",
    "Research and Development",
    "Sales/Business Development",
    "Sustainability/ESG",
]


class NotFoundError(Exception):
    pass


class EditSaveError(Exception):
    pass


def clean_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_key(value) -> str:
    text = clean_text(value).casefold().replace("&", "and")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


FUNCTION_LOOKUP = {normalize_key(value): value for value in WEBSITE_FUNCTIONS}
# The approved workbook uses the plural label, while the live 12twenty option is singular.
FUNCTION_LOOKUP[normalize_key("Law/Legal Services")] = "Law/Legal Service"


def resolve_website_function(excel_value: str) -> str:
    return FUNCTION_LOOKUP.get(normalize_key(excel_value), "")


def make_absolute_url(href: str) -> str:
    href = clean_text(href)
    return urljoin(BASE_URL, href) if href else ""


def job_detail_url_to_edit_url(href: str) -> str:
    """Convert /jobPostings/<id>?... into the confirmed direct /edit/ route."""
    url = make_absolute_url(href)
    if not url:
        return ""

    without_query = url.split("?", 1)[0].rstrip("/")
    if without_query.casefold().endswith("/edit"):
        return without_query + "/"
    return without_query + "/edit/"


def get_or_create_12twenty_page(context):
    for candidate in context.pages:
        try:
            if TWELVETWENTY_HOST in (candidate.url or ""):
                return candidate
        except Exception:
            continue

    page = context.new_page()
    page.goto(COMPANIES_URL)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=15000)
    except Exception:
        pass
    return page


def maybe_wait(page, seconds: float = 1.0):
    time.sleep(seconds)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=5000)
    except Exception:
        pass


def first_visible(locator, timeout_ms: int = 15000):
    locator.first.wait_for(state="visible", timeout=timeout_ms)
    return locator.first


def click_first_visible(locator, timeout_ms: int = 15000):
    element = first_visible(locator, timeout_ms=timeout_ms)
    element.click()
    return element


def find_main_header_columns(ws, args) -> Dict[str, Optional[int]]:
    headers = [clean_text(cell.value) for cell in ws[1]]

    def find_col(header_name: str, required: bool = True) -> Optional[int]:
        matches = [
            index + 1
            for index, header in enumerate(headers)
            if header.casefold() == clean_text(header_name).casefold()
        ]
        if matches:
            return matches[0]
        if required:
            raise ValueError(
                f"Missing required header: {header_name}\nFound headers: {headers}"
            )
        return None

    return {
        "company": find_col(args.company_col),
        "job": find_col(args.job_col),
        "function": find_col(args.function_col),
        "status": find_col(args.status_col),
        "automation_notes": find_col(args.automation_notes_col, required=False),
        "last_attempt": find_col(args.last_attempt_col, required=False),
    }


def ensure_optional_columns(ws, cols: Dict[str, Optional[int]], args):
    if cols.get("automation_notes") is None:
        cols["automation_notes"] = ws.max_column + 1
        ws.cell(row=1, column=cols["automation_notes"]).value = args.automation_notes_col

    if cols.get("last_attempt") is None:
        cols["last_attempt"] = ws.max_column + 1
        ws.cell(row=1, column=cols["last_attempt"]).value = args.last_attempt_col

    return cols


def load_rows(ws, cols: Dict[str, int], args) -> List[dict]:
    """
    Select status-matching rows, but detect function conflicts across the whole sheet.

    Looking across all statuses prevents a conflicting duplicate from becoming eligible
    on a later batch after its counterpart was already marked NOT FOUND.
    """
    all_rows = []
    for row_num in range(2, ws.max_row + 1):
        company = clean_text(ws.cell(row=row_num, column=cols["company"]).value)
        job_title = clean_text(ws.cell(row=row_num, column=cols["job"]).value)
        excel_function = clean_text(ws.cell(row=row_num, column=cols["function"]).value)
        status = clean_text(ws.cell(row=row_num, column=cols["status"]).value)

        if not company or not job_title:
            continue

        all_rows.append(
            {
                "excel_row_number": row_num,
                "company": company,
                "job_title": job_title,
                "excel_function": excel_function,
                "website_function": resolve_website_function(excel_function),
                "status_before": status,
                "duplicate_group_size": 1,
                "duplicate_conflict": False,
                "conflict_details": "",
            }
        )

    groups: Dict[tuple, List[dict]] = {}
    for row in all_rows:
        key = (normalize_key(row["company"]), normalize_key(row["job_title"]))
        groups.setdefault(key, []).append(row)

    for group_rows in groups.values():
        for row in group_rows:
            row["duplicate_group_size"] = len(group_rows)

        if len(group_rows) <= 1:
            continue

        signatures = {
            normalize_key(row["website_function"] or row["excel_function"])
            for row in group_rows
            if clean_text(row["website_function"] or row["excel_function"])
        }
        if len(signatures) <= 1:
            continue

        row_summary = " | ".join(
            f"row {row['excel_row_number']}: {row['excel_function'] or '(blank)'}"
            for row in group_rows
        )
        details = (
            "CONFLICTING FINAL FUNCTIONS: the same Company Name + Job Title has "
            f"different Final Function values. {row_summary}"
        )
        for row in group_rows:
            row["duplicate_conflict"] = True
            row["conflict_details"] = details

    status_filter = clean_text(args.status_filter)
    selected = []
    for row in all_rows:
        if status_filter.casefold() != "all":
            if row["status_before"].casefold() != status_filter.casefold():
                continue
        selected.append(row)

    if args.max_rows and args.max_rows > 0:
        selected = selected[: args.max_rows]
    return selected


def save_workbook_atomic(wb, excel_path: Path):
    temp_path = excel_path.with_name(
        f".{excel_path.stem}.tmp_save_"
        f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}{excel_path.suffix}"
    )
    try:
        wb.save(temp_path)
        temp_path.replace(excel_path)
    except PermissionError:
        print("\nERROR: Could not save the Excel file.")
        print("Close the workbook in Excel, then run the script again.")
        try:
            temp_path.unlink(missing_ok=True)
        except Exception:
            pass
        raise
    except Exception:
        try:
            temp_path.unlink(missing_ok=True)
        except Exception:
            pass
        raise


def create_backup(excel_path: Path) -> Path:
    backup_dir = excel_path.parent / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup_path = backup_dir / (
        f"{excel_path.stem}_BACKUP_BEFORE_FUNCTION_UPDATE_"
        f"{datetime.now().strftime('%Y%m%d_%H%M%S')}{excel_path.suffix}"
    )
    shutil.copy2(excel_path, backup_path)
    return backup_path


def update_excel_row(
    wb,
    ws,
    excel_path: Path,
    cols: Dict[str, int],
    row_num: int,
    new_status: Optional[str],
    note: str,
):
    if new_status is not None:
        ws.cell(row=row_num, column=cols["status"]).value = new_status
    ws.cell(row=row_num, column=cols["automation_notes"]).value = clean_text(note)[:32000]
    ws.cell(row=row_num, column=cols["last_attempt"]).value = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )
    save_workbook_atomic(wb, excel_path)


def safe_stop_requested(stop_file: Path) -> bool:
    try:
        return stop_file.exists()
    except Exception:
        return False


def collect_company_results(page) -> List[dict]:
    candidates = page.locator("td.table-primary-col a")
    results = []
    seen = set()
    try:
        count = candidates.count()
    except Exception:
        count = 0

    for index in range(count):
        anchor = candidates.nth(index)
        try:
            if not anchor.is_visible(timeout=1000):
                continue
            text = clean_text(anchor.inner_text(timeout=3000))
            href = clean_text(anchor.get_attribute("href", timeout=3000))
        except Exception:
            continue
        if not text:
            continue
        key = (normalize_key(text), href)
        if key in seen:
            continue
        seen.add(key)
        results.append({"text": text, "href": href})
    return results


def click_company_result_by_text(page, result_text: str):
    exact = re.compile(r"^\s*" + re.escape(result_text) + r"\s*$", re.I)
    candidates = [
        page.locator("td.table-primary-col a").filter(has_text=exact),
        page.get_by_role("link", name=exact),
    ]
    for candidate in candidates:
        try:
            if candidate.count() > 0:
                click_first_visible(candidate, timeout_ms=20000)
                return
        except Exception:
            continue
    raise NotFoundError(f"Company result disappeared before clicking: {result_text}")


def find_and_click_company(page, company: str):
    page.goto(COMPANIES_URL)
    maybe_wait(page, 1.5)

    company = clean_text(company)
    if not company:
        raise NotFoundError("Blank company name")

    employer_input = page.get_by_label("Employer Name")
    employer_input.wait_for(state="visible", timeout=20000)
    employer_input.fill(company)
    employer_input.press("Enter")
    maybe_wait(page, 2.5)

    results = collect_company_results(page)
    if not results:
        raise NotFoundError(f"Company not found: {company}")

    target = normalize_key(company)
    exact = [result for result in results if normalize_key(result["text"]) == target]
    if exact:
        print(f"Company exact match selected: {exact[0]['text']}")
        click_company_result_by_text(page, exact[0]["text"])
        maybe_wait(page, 1.5)
        return

    partial = [
        result
        for result in results
        if target in normalize_key(result["text"])
        or normalize_key(result["text"]) in target
    ]
    if len(partial) == 1:
        print(f"Company close match selected: {partial[0]['text']}")
        click_company_result_by_text(page, partial[0]["text"])
        maybe_wait(page, 1.5)
        return

    names = " | ".join(result["text"] for result in results[:10])
    raise NotFoundError(
        f"No unambiguous company match for '{company}'. Visible results: {names}"
    )


def open_oci_job_listings(page):
    tab = page.get_by_text("OCI and Job Listings", exact=True)
    try:
        click_first_visible(tab, timeout_ms=20000)
    except PlaywrightTimeoutError as exc:
        raise NotFoundError("Could not open OCI and Job Listings tab") from exc
    page.locator("#jobPostingsContent").wait_for(state="visible", timeout=20000)
    maybe_wait(page, 1.2)


def collect_visible_job_records(page) -> List[dict]:
    """Scrape listing title, URL, and its own Application Closed badge in one pass."""
    root = page.locator("#jobPostingsContent")
    try:
        root.wait_for(state="visible", timeout=20000)
    except Exception:
        return []

    records = root.locator("a").evaluate_all(
        """anchors => anchors.map(anchor => {
          const href = anchor.getAttribute('href') || '';
          const text = (anchor.innerText || '').replace(/\\s+/g, ' ').trim();
          if (!href.includes('jobPostings') || !text) return null;
          const row = anchor.closest('tr') || anchor.closest('li') ||
            anchor.closest('.panel') || anchor.parentElement;
          const badges = row ? [...row.querySelectorAll('span.badge.application-closed')] : [];
          const closed = badges.some(badge =>
            (badge.innerText || '').replace(/\\s+/g, ' ').trim().toLowerCase() ===
              'application closed'
          );
          return {
            text,
            href,
            application_closed: closed,
            badge_text: badges.map(badge =>
              (badge.innerText || '').replace(/\\s+/g, ' ').trim()
            ).join(' | '),
            row_text: (row?.innerText || '').replace(/\\s+/g, ' ').trim()
          };
        }).filter(Boolean)"""
    )

    deduped: Dict[str, dict] = {}
    for record in records:
        href = make_absolute_url(record.get("href", ""))
        if not href:
            continue
        if href not in deduped:
            deduped[href] = {
                "text": clean_text(record.get("text", "")),
                "href": href,
                "application_closed": bool(record.get("application_closed")),
                "badge_text": clean_text(record.get("badge_text", "")),
                "row_text": clean_text(record.get("row_text", "")),
            }
        elif record.get("application_closed"):
            deduped[href]["application_closed"] = True
            deduped[href]["badge_text"] = clean_text(record.get("badge_text", ""))
    return list(deduped.values())


def exact_title_records(records: List[dict], job_title: str) -> List[dict]:
    target = normalize_key(job_title)
    return [record for record in records if normalize_key(record.get("text")) == target]


def get_load_more_button(page):
    candidates = [
        page.locator('button[ng-click="$ctrl.loadMore()"]'),
        page.locator('button[ng-click*="loadMore"]'),
        page.get_by_role("button", name=re.compile(r"Load\s+more\s+results", re.I)),
        page.locator("button").filter(has_text=re.compile(r"Load\s+more", re.I)),
    ]
    for locator in candidates:
        try:
            count = locator.count()
        except Exception:
            continue
        for index in range(min(count, 5)):
            element = locator.nth(index)
            try:
                if element.is_visible(timeout=700) and element.is_enabled(timeout=700):
                    return element
            except Exception:
                continue
    return None


def has_visible_load_more(page) -> bool:
    return get_load_more_button(page) is not None


def click_load_more_once(page) -> bool:
    try:
        page.mouse.wheel(0, 2500)
        maybe_wait(page, 0.3)
    except Exception:
        pass

    button = get_load_more_button(page)
    if button is None:
        return False

    before = len(collect_visible_job_records(page))
    try:
        button.scroll_into_view_if_needed(timeout=5000)
    except Exception:
        pass

    clicked = False
    for click_action in (
        lambda: button.click(timeout=10000),
        lambda: button.click(timeout=10000, force=True),
        lambda: button.evaluate("element => element.click()"),
    ):
        try:
            click_action()
            clicked = True
            break
        except Exception:
            continue
    if not clicked:
        return False

    try:
        page.wait_for_function(
            """before => {
              const root = document.querySelector('#jobPostingsContent');
              if (!root) return false;
              return [...root.querySelectorAll('a')].filter(a =>
                (a.getAttribute('href') || '').includes('jobPostings') &&
                (a.innerText || '').trim()
              ).length > before;
            }""",
            arg=before,
            timeout=10000,
        )
    except Exception:
        maybe_wait(page, 1.5)
    return True


def load_more_action(
    matches: List[dict],
    expect_duplicates: bool,
    load_more_available: bool,
    clicks: int,
    max_load_more: int,
) -> str:
    """Decide whether another page is necessary without over-loading results."""
    duplicate_scan_required = expect_duplicates or len(matches) > 1
    eligible_closed_match = any(
        record.get("application_closed") for record in matches
    )

    if duplicate_scan_required:
        if not load_more_available:
            return "stop_complete"
        if clicks >= max_load_more:
            return "incomplete_duplicates"
        return "load_duplicates"

    if eligible_closed_match:
        return "stop_match_found"

    if not load_more_available:
        return "stop_no_more_results"
    if clicks >= max_load_more:
        return "incomplete_match_search"
    return "load_for_match"


def collect_matching_job_links(
    page,
    job_title: str,
    max_load_more: int,
    expect_duplicates: bool = False,
) -> tuple[List[dict], dict]:
    """
    Load more only when it can change the decision.

    - One visible exact closed match and no Excel duplicate: stop immediately.
    - No eligible exact closed match: load incrementally until one appears.
    - Excel duplicates or multiple website matches: finish the duplicate scan.
    """
    clicks = 0
    scan_complete = True
    warning = ""

    while True:
        records = collect_visible_job_records(page)
        matches = exact_title_records(records, job_title)
        load_more_available = has_visible_load_more(page)
        action = load_more_action(
            matches,
            expect_duplicates=expect_duplicates,
            load_more_available=load_more_available,
            clicks=clicks,
            max_load_more=max_load_more,
        )

        if action.startswith("stop_"):
            break

        if action == "incomplete_duplicates":
            scan_complete = False
            warning = (
                "Duplicate scan incomplete: Load More is still visible after the "
                "configured maximum. No listing will be edited. Increase "
                "--max-load-more."
            )
            break

        if action == "incomplete_match_search":
            scan_complete = False
            warning = (
                "Eligible closed-listing search incomplete: no exact Application "
                "Closed match was visible before the configured maximum, and Load "
                "More is still available. No listing will be edited."
            )
            break

        if action == "load_duplicates":
            reason = "to finish checking expected/detected duplicate listings"
        else:
            reason = "because no eligible closed exact-title match was visible"
        print(f"Clicked Load More ({clicks + 1}/{max_load_more}) {reason}.")

        if not click_load_more_once(page):
            scan_complete = False
            warning = "Load More was required but could not be clicked. No listing will be edited."
            break
        clicks += 1

    records = collect_visible_job_records(page)
    matches = exact_title_records(records, job_title)
    info = {
        "load_more_clicks": clicks,
        "scan_complete": scan_complete,
        "load_more_warning": warning,
        "duplicate_scan_required": expect_duplicates or len(matches) > 1,
    }

    if not matches:
        raise NotFoundError(
            f"Exact job title not found after {clicks} Load More click(s): {job_title}"
        )
    return matches, info


def click_edit(page):
    exact = re.compile(r"^\s*Edit\s*$", re.I)
    candidates = [
        page.locator("div.entity-detail-alerts-container a").filter(has_text=exact),
        page.get_by_role("link", name=exact),
        page.get_by_text("Edit", exact=True),
    ]
    for candidate in candidates:
        try:
            if candidate.count() > 0:
                click_first_visible(candidate, timeout_ms=20000)
                get_active_job_edit_form(page)
                return
        except Exception:
            continue
    raise EditSaveError("Could not open the job posting with the visible Edit button")


def get_active_job_edit_form(page, timeout_ms: int = 20000):
    # During Angular route changes, the prior and new edit forms can briefly coexist.
    # The newly appended visible form is the one associated with the current URL.
    form = page.locator("#edit-job-posting-page:visible").last
    form.wait_for(state="visible", timeout=timeout_ms)
    form.locator("select#FunctionIds").first.wait_for(
        state="attached", timeout=10000
    )
    return form


def open_job_edit_page(page, href: str):
    detail_url = make_absolute_url(href)
    edit_url = job_detail_url_to_edit_url(href)
    direct_errors = []

    for attempt in range(2):
        try:
            page.goto(edit_url)
            page.wait_for_load_state("domcontentloaded", timeout=20000)
            return get_active_job_edit_form(page)
        except Exception as exc:
            direct_errors.append(f"attempt {attempt + 1}: {repr(exc)}")

    try:
        page.goto(detail_url)
        page.wait_for_load_state("domcontentloaded", timeout=20000)
        click_edit(page)
        return get_active_job_edit_form(page)
    except Exception as fallback_error:
        raise EditSaveError(
            "Could not open the job edit page by direct /edit URL or Edit fallback. "
            f"Direct errors: {' | '.join(direct_errors)}. "
            f"Fallback error: {repr(fallback_error)}. Detail URL: {detail_url}"
        ) from fallback_error


def get_job_function_group(page, form=None):
    form = form or get_active_job_edit_form(page)
    function_select = form.locator("select#FunctionIds").first
    function_select.wait_for(state="attached", timeout=20000)
    group = function_select.locator(
        "xpath=ancestor::div[contains(concat(' ', normalize-space(@class), ' '), ' form-group ')][1]"
    )
    if group.count() == 0:
        raise EditSaveError("Could not scope the Job Function form group")
    label = clean_text(group.locator("label.control-label").first.inner_text(timeout=5000))
    if normalize_key(label) != normalize_key("Job Function"):
        raise EditSaveError(
            f"Expected the Job Function field but scoped '{label or '(blank label)'}'"
        )
    return group.first


def selected_job_functions(page, group=None) -> List[str]:
    scope = group or get_job_function_group(page)
    return [
        clean_text(value)
        for value in scope.locator("select#FunctionIds option:checked").all_inner_texts()
        if clean_text(value)
    ]


def available_job_functions(page, group=None) -> List[str]:
    scope = group or get_job_function_group(page)
    return [
        clean_text(value)
        for value in scope.locator("select#FunctionIds option").all_inner_texts()
        if clean_text(value)
    ]


def ensure_dropdown_open(group):
    button = group.locator("button.multiselect.dropdown-toggle").first
    button.wait_for(state="visible", timeout=10000)
    expanded = clean_text(button.get_attribute("aria-expanded"))
    if expanded.casefold() != "true":
        button.click()
    group.locator("li.multiselect-all label.checkbox").first.wait_for(
        state="visible", timeout=10000
    )


def set_exact_job_function(page, target_function: str, group=None):
    group = group or get_job_function_group(page)
    ensure_dropdown_open(group)

    filter_input = group.locator("li.filter input[aria-label='Filter options']").first
    if filter_input.count() == 0:
        filter_input = group.locator("li.filter input").first
    filter_input.wait_for(state="visible", timeout=10000)
    filter_input.fill("")

    select_all_label = group.locator("li.multiselect-all label.checkbox").first
    select_all_input = select_all_label.locator("input[type='checkbox']").first

    # In the normal state this performs the requested two clicks: select all, then
    # deselect all. If all options were already selected, one click safely clears them.
    if not select_all_input.is_checked():
        select_all_label.click()
        maybe_wait(page, 0.3)
    select_all_label.click()
    maybe_wait(page, 0.4)

    remaining = selected_job_functions(page, group)
    if remaining:
        raise EditSaveError(
            "Select All clearing did not produce a blank Job Function field. "
            f"Still selected: {', '.join(remaining)}"
        )

    filter_input.fill(target_function)
    maybe_wait(page, 0.4)
    exact = re.compile(r"^\s*" + re.escape(target_function) + r"\s*$", re.I)
    labels = group.locator("li:not(.multiselect-item) label.checkbox").filter(
        has_text=exact
    )
    if labels.count() != 1:
        visible_options = " | ".join(available_job_functions(page, group))
        raise EditSaveError(
            f"Expected exactly one Job Function option for '{target_function}', "
            f"found {labels.count()}. Available: {visible_options}"
        )
    labels.first.click()
    maybe_wait(page, 0.4)

    selected = selected_job_functions(page, group)
    if [normalize_key(value) for value in selected] != [normalize_key(target_function)]:
        raise EditSaveError(
            f"Job Function selection did not resolve to exactly '{target_function}'. "
            f"Selected: {', '.join(selected) or '(none)'}"
        )

    try:
        group.locator("button.multiselect.dropdown-toggle").first.click()
    except Exception:
        page.keyboard.press("Escape")


def click_save(page, form=None):
    form = form or get_active_job_edit_form(page)
    candidates = [
        form.locator('button[tt-click="editPostingCtrl.saveDraft()"]')
        .filter(has_text=re.compile(r"^\s*Save\s*$", re.I)),
        form.locator("button.btn-school").filter(
            has_text=re.compile(r"^\s*Save\s*$", re.I)
        ),
    ]
    last_error = None
    for candidate in candidates:
        try:
            count = candidate.count()
        except Exception as exc:
            last_error = exc
            continue
        for index in range(count):
            button = candidate.nth(index)
            try:
                if button.is_visible(timeout=1000) and button.is_enabled(timeout=1000):
                    button.click(timeout=15000)
                    maybe_wait(page, 3.0)
                    return
            except Exception as exc:
                last_error = exc
    raise EditSaveError(f"Could not click the exact Save button. Last error: {repr(last_error)}")


def process_closed_listing(
    page,
    record: dict,
    target_function: str,
    live: bool,
    index: int,
    total: int,
) -> dict:
    detail = {
        "listing_number": index,
        "total_closed_listings": total,
        "href": record["href"],
        "application_closed": record.get("application_closed", False),
        "current_functions": "",
        "target_function": target_function,
        "status": "",
        "error": "",
    }
    try:
        if not record.get("application_closed"):
            raise EditSaveError("Application Closed badge was not present on this listing row")

        form = open_job_edit_page(page, record["href"])
        group = get_job_function_group(page, form)
        available = available_job_functions(page, group)
        if normalize_key(target_function) not in {normalize_key(value) for value in available}:
            raise EditSaveError(
                f"Approved function '{target_function}' is not available on the edit page"
            )

        current = selected_job_functions(page, group)
        detail["current_functions"] = ", ".join(current)
        print(f"  Closed listing {index}/{total}: {record['href']}")
        print(f"    Current Job Function: {detail['current_functions'] or '(none)'}")
        print(f"    Target Job Function: {target_function}")

        if [normalize_key(value) for value in current] == [normalize_key(target_function)]:
            detail["status"] = "already correct"
            return detail

        if not live:
            detail["status"] = "dry run - would replace Job Function"
            return detail

        set_exact_job_function(page, target_function, group)
        click_save(page, form)
        detail["status"] = "updated and saved"
        return detail
    except Exception as exc:
        detail["status"] = "error"
        detail["error"] = repr(exc)
        return detail


def build_base_result(row: dict, live: bool) -> dict:
    return {
        "excel_row_number": row.get("excel_row_number", ""),
        "company": row.get("company", ""),
        "job_title": row.get("job_title", ""),
        "excel_function": row.get("excel_function", ""),
        "website_function": row.get("website_function", ""),
        "status_before": row.get("status_before", ""),
        "excel_duplicate_group_size": row.get("duplicate_group_size", 1),
        "duplicate_conflict": row.get("duplicate_conflict", False),
        "conflict_details": row.get("conflict_details", ""),
        "mode": "LIVE" if live else "DRY_RUN",
        "exact_listings_found": 0,
        "closed_listings_found": 0,
        "non_closed_listings_skipped": 0,
        "load_more_clicks": 0,
        "load_more_warning": "",
        "duplicate_scan_required": False,
        "updated": 0,
        "already_correct": 0,
        "errors": 0,
        "listing_details": "",
        "result_status": "",
        "excel_status_after": row.get("status_before", ""),
        "error": "",
    }


def conflict_result(row: dict, live: bool) -> dict:
    result = build_base_result(row, live)
    result["result_status"] = "not found - conflicting Final Function duplicate"
    result["excel_status_after"] = "NOT FOUND" if live else row.get("status_before", "")
    result["error"] = row.get("conflict_details", "")
    return result


def invalid_function_result(row: dict, live: bool) -> dict:
    result = build_base_result(row, live)
    result["result_status"] = "error - invalid or blank Final Function"
    result["error"] = (
        f"Final Function '{row.get('excel_function', '')}' does not map to an exact "
        "approved 12twenty Job Function option."
    )
    return result


def process_row_on_current_company(page, row: dict, live: bool, max_load_more: int) -> dict:
    result = build_base_result(row, live)
    matches, load_info = collect_matching_job_links(
        page,
        row["job_title"],
        max_load_more=max_load_more,
        expect_duplicates=row.get("duplicate_group_size", 1) > 1,
    )
    result["exact_listings_found"] = len(matches)
    result["load_more_clicks"] = load_info["load_more_clicks"]
    result["load_more_warning"] = load_info["load_more_warning"]
    result["duplicate_scan_required"] = load_info["duplicate_scan_required"]

    if not load_info["scan_complete"]:
        result["result_status"] = "not found - incomplete duplicate scan"
        result["excel_status_after"] = "NOT FOUND" if live else row.get("status_before", "")
        result["error"] = load_info["load_more_warning"]
        return result

    closed = [record for record in matches if record.get("application_closed")]
    not_closed = [record for record in matches if not record.get("application_closed")]
    result["closed_listings_found"] = len(closed)
    result["non_closed_listings_skipped"] = len(not_closed)

    print(f"Exact-title listings found: {len(matches)}")
    print(f"Eligible Application Closed listings: {len(closed)}")
    if not_closed:
        print(f"Skipped without editing because not closed: {len(not_closed)}")

    if not closed:
        result["result_status"] = "not found - no closed exact-title listing"
        result["excel_status_after"] = "NOT FOUND" if live else row.get("status_before", "")
        result["error"] = (
            "Exact-title listing(s) were found, but none had the Application Closed badge"
        )
        return result

    details = []
    for index, record in enumerate(closed, start=1):
        details.append(
            process_closed_listing(
                page,
                record,
                row["website_function"],
                live,
                index,
                len(closed),
            )
        )

    result["updated"] = sum(item["status"] == "updated and saved" for item in details)
    result["already_correct"] = sum(item["status"] == "already correct" for item in details)
    result["errors"] = sum(item["status"] == "error" for item in details)
    result["listing_details"] = " || ".join(
        f"#{item['listing_number']}/{item['total_closed_listings']} "
        f"{item['status']}; current=[{item['current_functions']}]; "
        f"target=[{item['target_function']}]; url={item['href']}; error={item['error']}"
        for item in details
    )

    if result["errors"]:
        result["result_status"] = (
            f"error - closed listings {len(closed)}, updated {result['updated']}, "
            f"already correct {result['already_correct']}, errors {result['errors']}"
        )
        return result

    if live:
        result["result_status"] = (
            f"completed - closed listings {len(closed)}, updated {result['updated']}, "
            f"already correct {result['already_correct']}, open skipped {len(not_closed)}"
        )
        result["excel_status_after"] = "Completed"
    else:
        would_update = sum(
            item["status"] == "dry run - would replace Job Function" for item in details
        )
        result["result_status"] = (
            f"dry run - closed listings {len(closed)}, would update {would_update}, "
            f"already correct {result['already_correct']}, open skipped {len(not_closed)}"
        )
    return result


def not_found_result(row: dict, live: bool, message: str) -> dict:
    result = build_base_result(row, live)
    result["result_status"] = "not found"
    result["excel_status_after"] = "NOT FOUND" if live else row.get("status_before", "")
    result["error"] = clean_text(message)
    return result


def error_result(row: dict, live: bool, error: Exception) -> dict:
    result = build_base_result(row, live)
    result["result_status"] = "error - left as Not Completed"
    result["error"] = repr(error)
    return result


def clone_cached_result(cached: dict, row: dict) -> dict:
    result = copy.deepcopy(cached)
    result["excel_row_number"] = row["excel_row_number"]
    result["status_before"] = row["status_before"]
    result["result_status"] += " (reused identical duplicate-group result)"
    if result["excel_status_after"] not in {"Completed", "NOT FOUND"}:
        result["excel_status_after"] = row["status_before"]
    return result


def result_note(result: dict) -> str:
    pieces = [result.get("result_status", "")]
    for key in ("error", "load_more_warning", "conflict_details", "listing_details"):
        value = clean_text(result.get(key, ""))
        if value and value not in pieces:
            pieces.append(value)
    return " | ".join(piece for piece in pieces if piece)


def write_csv_log(results: List[dict], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    path = output_dir / (
        "job_function_update_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".csv"
    )
    fieldnames = [
        "excel_row_number",
        "company",
        "job_title",
        "excel_function",
        "website_function",
        "status_before",
        "excel_duplicate_group_size",
        "duplicate_conflict",
        "conflict_details",
        "mode",
        "exact_listings_found",
        "closed_listings_found",
        "non_closed_listings_skipped",
        "load_more_clicks",
        "load_more_warning",
        "duplicate_scan_required",
        "updated",
        "already_correct",
        "errors",
        "result_status",
        "excel_status_after",
        "error",
        "listing_details",
    ]
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        for result in results:
            writer.writerow({key: result.get(key, "") for key in fieldnames})
    return path


def write_manual_review_log(results: List[dict], output_dir: Path) -> Optional[Path]:
    review = [
        result
        for result in results
        if result.get("result_status", "").casefold().startswith(("not found", "error"))
        or result.get("duplicate_conflict")
        or result.get("load_more_warning")
    ]
    if not review:
        return None

    output_dir.mkdir(parents=True, exist_ok=True)
    path = output_dir / (
        "job_function_manual_review_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".txt"
    )
    with path.open("w", encoding="utf-8") as handle:
        handle.write("12twenty Job Function rows needing review\n")
        handle.write("=" * 75 + "\n\n")
        for result in review:
            handle.write(f"Excel row: {result.get('excel_row_number', '')}\n")
            handle.write(f"Company: {result.get('company', '')}\n")
            handle.write(f"Job Title: {result.get('job_title', '')}\n")
            handle.write(f"Final Function: {result.get('excel_function', '')}\n")
            handle.write(f"Result: {result.get('result_status', '')}\n")
            handle.write(f"Reason: {result_note(result)}\n")
            handle.write("-" * 75 + "\n\n")
    return path


def parse_args():
    default_excel = str(
        Path(__file__).resolve().parents[1]
        / "excels"
        / "Sample - Job Functions.xlsx"
    )
    default_log_dir = str(Path(__file__).resolve().parents[2] / "run_logs")
    parser = argparse.ArgumentParser(
        description=(
            "Set one approved Job Function on exact closed 12twenty job postings, "
            "with duplicate conflict blocking and direct edit URLs."
        )
    )
    parser.add_argument("--excel", default=default_excel)
    parser.add_argument("--sheet", default=None)
    parser.add_argument("--company-col", default="Company Name")
    parser.add_argument("--job-col", default="Job Title")
    parser.add_argument("--function-col", default="Final Function")
    parser.add_argument("--status-col", default="Status")
    parser.add_argument("--automation-notes-col", default="Automation Notes")
    parser.add_argument("--last-attempt-col", default="Last Automation Attempt")
    parser.add_argument("--status-filter", default="NOT COMPLETED")
    parser.add_argument("--max-rows", type=int, default=5)
    parser.add_argument("--max-load-more", type=int, default=2)
    parser.add_argument("--live", action="store_true")
    parser.add_argument("--no-update-excel", action="store_true")
    parser.add_argument("--cdp-url", default="http://localhost:9222")
    parser.add_argument("--log-dir", default=default_log_dir)
    parser.add_argument(
        "--stop-file",
        default=str(Path.home() / "Desktop" / "12twenty_stop_requested.txt"),
    )
    parser.add_argument("--no-reuse-company", action="store_true")
    return parser.parse_args()


def main():
    args = parse_args()
    excel_path = Path(args.excel).expanduser()
    log_dir = Path(args.log_dir).expanduser()
    stop_file = Path(args.stop_file).expanduser()

    if not excel_path.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    try:
        stop_file.unlink(missing_ok=True)
    except Exception:
        pass

    update_excel = bool(args.live and not args.no_update_excel)
    wb = load_workbook(excel_path)
    ws = wb[args.sheet] if args.sheet else wb[wb.sheetnames[0]]
    cols = find_main_header_columns(ws, args)

    if update_excel:
        cols = ensure_optional_columns(ws, cols, args)
        backup_path = create_backup(excel_path)
        print(f"Backup created: {backup_path}")
        save_workbook_atomic(wb, excel_path)

    rows = load_rows(ws, cols, args)
    print("=" * 80)
    print("12twenty Job Function Update")
    print(
        "Mode: LIVE - WILL SAVE 12TWENTY AND EXCEL CHANGES"
        if args.live
        else "Mode: DRY RUN - WILL NOT SAVE 12TWENTY OR EXCEL CHANGES"
    )
    print(f"Excel: {excel_path}")
    print(f"Status filter: {args.status_filter}")
    print(f"Rows selected this run: {len(rows)}")
    print(f"Max Load More clicks: {args.max_load_more}")
    print(f"Safe stop file: {stop_file}")
    print("=" * 80)

    if not rows:
        print("No rows selected. Nothing to do.")
        return

    results = []
    group_cache: Dict[tuple, dict] = {}

    with sync_playwright() as playwright:
        try:
            browser = playwright.chromium.connect_over_cdp(args.cdp_url)
        except Exception as exc:
            print("Could not connect to the Automation Chrome session.")
            print(f"Expected CDP URL: {args.cdp_url}")
            raise exc

        context = browser.contexts[0] if browser.contexts else browser.new_context()
        page = get_or_create_12twenty_page(context)
        page.set_default_timeout(20000)
        current_company_key = None
        current_company_profile_url = ""

        for row in rows:
            if safe_stop_requested(stop_file):
                print("\nSAFE STOP requested. Stopping before the next Excel row.")
                break

            print("\n" + "-" * 80)
            print(
                f"Excel row {row['excel_row_number']}: "
                f"{row['company']} | {row['job_title']}"
            )
            print(f"Final Function from Excel: {row['excel_function'] or '(blank)'}")
            if row["website_function"] != row["excel_function"]:
                print(
                    f"Exact 12twenty option used: {row['website_function'] or '(unmapped)'}"
                )

            cache_key = (
                normalize_key(row["company"]),
                normalize_key(row["job_title"]),
                normalize_key(row["website_function"]),
            )

            try:
                if row["duplicate_conflict"]:
                    result = conflict_result(row, args.live)
                elif not row["website_function"]:
                    result = invalid_function_result(row, args.live)
                elif cache_key in group_cache:
                    result = clone_cached_result(group_cache[cache_key], row)
                    print("Reusing the result from an identical Excel duplicate group.")
                else:
                    row_company_key = normalize_key(row["company"])
                    if args.no_reuse_company or row_company_key != current_company_key:
                        print(f"Searching company: {row['company']}")
                        find_and_click_company(page, row["company"])
                        current_company_profile_url = page.url
                        current_company_key = row_company_key
                    else:
                        print(f"Reusing company profile: {row['company']}")
                        page.goto(current_company_profile_url)
                        maybe_wait(page, 1.0)

                    open_oci_job_listings(page)
                    result = process_row_on_current_company(
                        page,
                        row,
                        live=args.live,
                        max_load_more=args.max_load_more,
                    )
                    group_cache[cache_key] = copy.deepcopy(result)
            except NotFoundError as exc:
                result = not_found_result(row, args.live, str(exc))
                group_cache[cache_key] = copy.deepcopy(result)
                current_company_key = None
                current_company_profile_url = ""
            except Exception as exc:
                result = error_result(row, args.live, exc)
                current_company_key = None
                current_company_profile_url = ""

            print(f"Result: {result['result_status']}")
            if result.get("error"):
                print(f"Details: {result['error']}")

            if update_excel:
                new_status = result.get("excel_status_after")
                if new_status not in {"Completed", "NOT FOUND"}:
                    new_status = None
                update_excel_row(
                    wb,
                    ws,
                    excel_path,
                    cols,
                    row["excel_row_number"],
                    new_status,
                    result_note(result),
                )

            results.append(result)

    csv_path = write_csv_log(results, log_dir)
    manual_path = write_manual_review_log(results, log_dir)
    print("\n" + "=" * 80)
    print("Done.")
    print(f"CSV log: {csv_path}")
    if manual_path:
        print(f"Manual review log: {manual_path}")
    else:
        print("Manual review log: none needed")
    print("=" * 80)


if __name__ == "__main__":
    main()
