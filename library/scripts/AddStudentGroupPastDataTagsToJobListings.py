"""
12twenty Past Tags Automation - V14 Closed Listing Guard

Adds missing Past Data tags to job postings, with Load More support.

What it does:
1. Reads ONE Excel file with:
   - Company Name
   - Job Title
   - Student Groups
   - Status

2. Uses a HARDCODED mapping table:
   - Exact Student Groups value -> Past Data tag(s)

3. Handles duplicate job listings safely:
   - finds ALL matching job listings under the employer
   - opens each duplicate one by one
   - reads the website's current tags on that duplicate
   - skips duplicates that already have the required Past tags
   - updates duplicates missing the required Past tags

4. Conflict-safe rule:
   - If the Excel has duplicate rows with the same Company Name + Job Title
     but DIFFERENT required Past tags, the script will NOT automate those rows.
   - It leaves Status as Not completed and writes the issue to the manual-review log.

5. Load More rule:
   - Uses the confirmed 12twenty Load More button:
     <button ng-click="$ctrl.loadMore()">Load more results...</button>
   - Clicks Load More up to --max-load-more times when needed.
   - Also clicks Load More after a visible match is found so hidden duplicate postings
     can be checked, unless max load-more clicks is reached.

6. Faster, safer editing:
   - opens each matching posting's confirmed direct /edit/ URL first
   - retries direct edit once, then falls back to the visible Edit link
   - scopes tag and Save controls to the active visible job edit form
   - retries a transient duplicate failure once

7. Closed-listing guard:
   - requires the exact Application Closed badge before editing any posting
   - when duplicate title matches exist, only edits closed postings whose
     visible relative age is at least two months old
   - skips newer or unknown-age duplicates and records the reason in logs

8. In LIVE mode:
   - Successfully updated / already complete -> marks Excel Status as Completed
   - Company/job not found -> marks Excel Status as NOT FOUND
   - Edit/save error -> leaves Excel Status as Not completed

9. Safety:
   - saves Excel through a temporary workbook before replacing the original
   - supports a stop file and checks it between rows

Default mode is DRY RUN.
Add --live only when ready to actually save changes.
"""

import argparse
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
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

BASE_URL = os.environ.get("TWELVETWENTY_BASE_URL", "https://your-school.admin.12twenty.com").rstrip("/")
COMPANIES_URL = f"{BASE_URL}/Companies#/Companies"

TWELVETWENTY_HOST = urlsplit(BASE_URL).netloc
TWELVETWENTY_HOME_URL = f"{BASE_URL}/Companies#/Companies"
DUPLICATE_MIN_AGE_MONTHS = 2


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


def make_absolute_url(href: str) -> str:
    """Convert 12twenty relative URLs like /jobPostings#/... into full URLs."""
    href = clean_text(href)
    if not href:
        return href
    return urljoin(BASE_URL, href)


# ---------------------------------------------------------------------------
# HARDCODED TAG LOGIC
# The groups below are samples. Replace them with your own school's groups.
# Each key is a Student Groups tag from Excel.
# Each value is the Past Data tag(s) that should be added on 12twenty.
# ---------------------------------------------------------------------------

RAW_STUDENT_GROUP_TO_PAST_TAGS: Dict[str, List[str]] = {
    "BBA 2025": ["Past BBA Data"],
    "BBA 2026": ["Past BBA Data"],
    "MSc 2025": ["Past MSc Data"],
    "MSc 2026": ["Past MSc Data"],
    "MBA 2025": ["Past MBA Data"],
    "MBA 2026": ["Past MBA Data"],
    "BBA-MSc 2026": ["Past BBA Data", "Past MSc Data"],
}

# Tags to intentionally ignore.
# These do not trigger any new Past tag.
IGNORE_STUDENT_GROUP_TAGS = {
    "Alumni",
    "Past MSc Data",
    "Past MBA Data",
    "Past BBA Data",
}


class NotFoundError(Exception):
    pass


class EditSaveError(Exception):
    pass


def clean_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_key(value) -> str:
    text = clean_text(value).casefold()
    text = text.replace("&", "and")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


STUDENT_GROUP_TO_PAST_TAGS = {
    normalize_key(k): v for k, v in RAW_STUDENT_GROUP_TO_PAST_TAGS.items()
}

IGNORE_KEYS = {normalize_key(k) for k in IGNORE_STUDENT_GROUP_TAGS}


def split_student_groups(student_groups_text: str) -> List[str]:
    text = clean_text(student_groups_text)
    if not text:
        return []
    parts = [clean_text(p) for p in text.split(",")]
    return [p for p in parts if p]


def infer_past_tags_hardcoded(student_groups_text: str) -> tuple[List[str], List[str], List[str]]:
    """
    Uses the hardcoded reviewed mapping.

    Returns:
      required_past_tags, mapped_source_tags, unmapped_source_tags
    """
    required = []
    mapped_source_tags = []
    unmapped_source_tags = []

    for group_tag in split_student_groups(student_groups_text):
        key = normalize_key(group_tag)

        if key in STUDENT_GROUP_TO_PAST_TAGS:
            mapped_source_tags.append(group_tag)
            for past_tag in STUDENT_GROUP_TO_PAST_TAGS[key]:
                if past_tag not in required:
                    required.append(past_tag)
        elif key in IGNORE_KEYS:
            mapped_source_tags.append(group_tag)
        else:
            unmapped_source_tags.append(group_tag)

    return required, mapped_source_tags, unmapped_source_tags


def past_tags_missing_from_web(required_tags: List[str], web_current_tags_text: str) -> List[str]:
    text = clean_text(web_current_tags_text).lower()
    missing = []

    for tag in required_tags:
        exact = tag.lower()
        short = " ".join(tag.split()[:2]).lower()  # Past BBA / Past MSc / Past MBA
        if exact not in text and short not in text:
            missing.append(tag)

    return missing


def has_any_past_tag(student_groups_text: str) -> bool:
    return re.search(r"\bPast\s+(BBA|MSc|MBA)\b", clean_text(student_groups_text), re.IGNORECASE) is not None


def row_needs_website_navigation(row: dict) -> bool:
    """
    True only when this row actually needs to open 12twenty.

    Rows with ambiguous duplicate conflicts or no required tags can be handled
    without searching/opening the company page.
    """
    if row.get("ambiguous_duplicate_conflict"):
        return False
    if not row.get("tags_to_add_list"):
        return False
    return True


def tags_signature(tags: List[str]) -> tuple:
    """Stable comparable representation of the required Past tags for conflict detection."""
    return tuple(sorted(clean_text(t) for t in tags if clean_text(t)))


def signature_to_text(signature: tuple) -> str:
    if not signature:
        return "(no required Past tags)"
    return " + ".join(signature)


def find_main_header_columns(ws, args) -> Dict[str, int]:
    headers = [clean_text(cell.value) for cell in ws[1]]

    def find_col(header_name: str, occurrence: int = 1, required: bool = True) -> Optional[int]:
        matches = [i + 1 for i, h in enumerate(headers) if h.casefold() == header_name.casefold()]
        if not matches:
            if required:
                raise ValueError(f"Missing required header: {header_name}\nFound headers: {headers}")
            return None
        if occurrence < 1 or occurrence > len(matches):
            raise ValueError(
                f"Header '{header_name}' occurrence {occurrence} requested, "
                f"but found only {len(matches)} occurrence(s). Columns: {matches}"
            )
        return matches[occurrence - 1]

    cols = {
        "company": find_col(args.company_col),
        "job": find_col(args.job_col, occurrence=args.job_col_occurrence),
        "student_groups": find_col(args.student_groups_col),
        "status": find_col(args.status_col, required=False),
        "notes": find_col(args.notes_col, required=False),
        "last_attempt": find_col(args.last_attempt_col, required=False),
    }

    if cols["status"] is None:
        cols["status"] = ws.max_column + 1
        ws.cell(row=1, column=cols["status"]).value = args.status_col

    return cols


def ensure_optional_columns(ws, cols: Dict[str, int], args) -> Dict[str, int]:
    if cols.get("notes") is None:
        cols["notes"] = ws.max_column + 1
        ws.cell(row=1, column=cols["notes"]).value = args.notes_col

    if cols.get("last_attempt") is None:
        cols["last_attempt"] = ws.max_column + 1
        ws.cell(row=1, column=cols["last_attempt"]).value = args.last_attempt_col

    return cols


def load_rows(ws, cols: Dict[str, int], args) -> List[dict]:
    """
    Load rows matching the Status filter, then flag risky duplicate groups.

    Risky duplicate group:
      Same Company Name + Job Title appears more than once in the selected rows,
      but the required Past tags are not identical across those rows.

    Example conflict:
      Row A: CIBC | Business Analyst Intern | Past BBA Data
      Row B: CIBC | Business Analyst Intern | Past MSc Data

    In that situation, the script should not guess which website duplicate belongs
    to which Excel row. It skips those rows and sends them to manual review.
    """
    rows = []
    status_filter = clean_text(args.status_filter)

    for row_num in range(2, ws.max_row + 1):
        company = clean_text(ws.cell(row=row_num, column=cols["company"]).value)
        job_title = clean_text(ws.cell(row=row_num, column=cols["job"]).value)
        student_groups = clean_text(ws.cell(row=row_num, column=cols["student_groups"]).value)
        status = clean_text(ws.cell(row=row_num, column=cols["status"]).value)

        if not company or not job_title:
            continue

        if status_filter.casefold() != "all":
            if status.casefold() != status_filter.casefold():
                continue

        required_tags, mapped_source_tags, unmapped_source_tags = infer_past_tags_hardcoded(student_groups)

        rows.append({
            "excel_row_number": row_num,
            "company": company,
            "job_title": job_title,
            "student_groups": student_groups,
            "status_before": status,
            "tags_to_add_list": required_tags,
            "tags_to_add": ", ".join(required_tags),
            "mapped_source_tags": ", ".join(mapped_source_tags),
            "unmapped_source_tags": ", ".join(unmapped_source_tags),
            "ambiguous_duplicate_conflict": False,
            "conflict_group_details": "",
        })

    # Detect risky duplicate rows BEFORE applying --max-rows, so a one-row batch
    # still knows whether that row belongs to a larger ambiguous duplicate group.
    groups: Dict[tuple, List[dict]] = {}
    for row in rows:
        group_key = (normalize_key(row["company"]), normalize_key(row["job_title"]))
        groups.setdefault(group_key, []).append(row)

    for group_rows in groups.values():
        if len(group_rows) <= 1:
            continue

        signatures = {tags_signature(r["tags_to_add_list"]) for r in group_rows}

        if len(signatures) > 1:
            signature_summary = " | ".join(sorted(signature_to_text(sig) for sig in signatures))
            row_numbers = ", ".join(str(r["excel_row_number"]) for r in group_rows)
            conflict_note = (
                f"AMBIGUOUS DUPLICATE TAG CONFLICT: same Company + Job Title appears "
                f"with different required Past tags. Excel rows: {row_numbers}. "
                f"Required tag sets: {signature_summary}"
            )

            for r in group_rows:
                r["ambiguous_duplicate_conflict"] = True
                r["conflict_group_details"] = conflict_note

    if args.max_rows and args.max_rows > 0:
        rows = rows[:args.max_rows]

    return rows

def save_workbook_or_stop(wb, excel_path: Path):
    """Save to a temporary workbook first, then atomically replace the original."""
    tmp_path = excel_path.with_name(
        f".{excel_path.stem}.tmp_save_"
        f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}{excel_path.suffix}"
    )

    try:
        wb.save(tmp_path)
        tmp_path.replace(excel_path)
    except PermissionError:
        print("\nERROR: Could not save the Excel file.")
        print("Close the workbook in Excel, then run the script again.")
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise


def safe_stop_requested(stop_file: Path) -> bool:
    """Return True when the manager has requested a stop between rows."""
    try:
        return stop_file.exists()
    except Exception:
        return False


def update_excel_row(wb, ws, excel_path: Path, cols: Dict[str, int], row_num: int, new_status: Optional[str], note: str):
    if new_status is not None:
        ws.cell(row=row_num, column=cols["status"]).value = new_status

    ws.cell(row=row_num, column=cols["notes"]).value = note[:32000]
    ws.cell(row=row_num, column=cols["last_attempt"]).value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    save_workbook_or_stop(wb, excel_path)


def first_visible(locator, timeout_ms=15000):
    locator.first.wait_for(state="visible", timeout=timeout_ms)
    return locator.first


def click_first_visible(locator, label: str, timeout_ms=15000):
    el = first_visible(locator, timeout_ms=timeout_ms)
    el.click()
    return el


def maybe_wait(page, seconds=1.0):
    time.sleep(seconds)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=5000)
    except Exception:
        pass



def collect_company_results(page) -> List[dict]:
    """
    Collect visible company search results from the Companies page.
    Returns text + href for each visible result.
    """
    candidates = page.locator("td.table-primary-col a")
    results = []
    seen = set()

    try:
        count = candidates.count()
    except Exception:
        count = 0

    for i in range(count):
        a = candidates.nth(i)
        try:
            text = clean_text(a.inner_text(timeout=3000))
            href = a.get_attribute("href", timeout=3000)
            visible = a.is_visible(timeout=1000)
        except Exception:
            continue

        if not visible or not text:
            continue

        key = (normalize_key(text), href or "")
        if key in seen:
            continue
        seen.add(key)

        results.append({
            "text": text,
            "href": href,
            "locator_index": i,
        })

    return results


def click_company_result_by_text(page, result_text: str):
    """
    Click a company result by its visible text, preferring the table result.
    """
    result = page.locator("td.table-primary-col a").filter(has_text=re.compile(r"^\s*" + re.escape(result_text) + r"\s*$", re.I))

    if result.count() == 0:
        result = page.locator("td.table-primary-col a").filter(has_text=result_text)

    if result.count() == 0:
        result = page.get_by_role("link", name=re.compile(r"^\s*" + re.escape(result_text) + r"\s*$", re.I))

    if result.count() == 0:
        raise NotFoundError(f"Company result disappeared before clicking: {result_text}")

    click_first_visible(result, f"company result for {result_text}", timeout_ms=20000)



def find_and_click_company(page, company: str):
    """
    Search company name, then prefer an exact normalized company-name match.

    Safer behavior:
    - If exact result exists, click it.
    - If no exact result exists but exactly one close/partial result exists, click it.
    - If no exact result exists and multiple partial results exist, do NOT guess.
      Mark as NOT FOUND/manual review instead.
    """
    page.goto(COMPANIES_URL)
    maybe_wait(page, 1.5)

    company = clean_text(company)
    if not company:
        raise NotFoundError("Blank company name")

    employer_input = page.get_by_label("Employer Name")
    employer_input.wait_for(state="visible", timeout=20000)
    employer_input.click()
    employer_input.fill(company)
    employer_input.press("Enter")
    maybe_wait(page, 2.5)

    target_norm = normalize_key(company)
    results = collect_company_results(page)

    if not results:
        raise NotFoundError(f"Company not found: {company}")

    exact_results = [r for r in results if normalize_key(r["text"]) == target_norm]

    if exact_results:
        chosen = exact_results[0]
        print(f"Company exact match selected: {chosen['text']}")
        click_company_result_by_text(page, chosen["text"])
        maybe_wait(page, 1.5)
        return

    partial_results = [
        r for r in results
        if target_norm in normalize_key(r["text"]) or normalize_key(r["text"]) in target_norm
    ]

    if len(partial_results) == 1:
        chosen = partial_results[0]
        print(f"Company partial match selected because it was the only close result: {chosen['text']}")
        click_company_result_by_text(page, chosen["text"])
        maybe_wait(page, 1.5)
        return

    if len(partial_results) > 1:
        names = " | ".join(r["text"] for r in partial_results[:10])
        raise NotFoundError(
            f"Ambiguous company search result for '{company}'. "
            f"No exact match found, and multiple close matches appeared: {names}"
        )

    # Fallback: if the table has exactly one visible result total, use it.
    if len(results) == 1:
        chosen = results[0]
        print(f"Company fallback selected because only one result appeared: {chosen['text']}")
        click_company_result_by_text(page, chosen["text"])
        maybe_wait(page, 1.5)
        return

    names = " | ".join(r["text"] for r in results[:10])
    raise NotFoundError(
        f"Company not found as an exact match for '{company}'. "
        f"Visible results were: {names}"
    )

def open_oci_job_listings(page):
    tab = page.get_by_text("OCI and Job Listings", exact=True)
    try:
        click_first_visible(tab, "OCI and Job Listings", timeout_ms=20000)
    except PlaywrightTimeoutError:
        raise RuntimeError("Could not open OCI and Job Listings tab")
    maybe_wait(page, 2.0)



def count_visible_job_links(page) -> int:
    """
    Count currently visible job posting links inside the job postings area.
    Used to confirm that clicking Load More actually loaded additional rows.
    """
    try:
        anchors = page.locator("#jobPostingsContent a")
        count = anchors.count()
    except Exception:
        return 0

    visible_count = 0
    for i in range(count):
        try:
            a = anchors.nth(i)
            href = a.get_attribute("href", timeout=1000) or ""
            text = clean_text(a.inner_text(timeout=1000))
            if a.is_visible(timeout=500) and text and "jobPostings" in href:
                visible_count += 1
        except Exception:
            continue
    return visible_count


def get_load_more_button(page):
    """
    Return a locator for the visible 12twenty Load More button if one exists.

    Confirmed 12twenty HTML:
        <button class="btn btn-default" ng-click="$ctrl.loadMore()">
            Load more results...
        </button>

    V12 specifically targets that button, then falls back to broader selectors.
    """
    candidates = [
        # Exact 12twenty Angular handler from the inspected HTML.
        page.locator('button[ng-click="$ctrl.loadMore()"]'),

        # Slightly broader Angular fallback.
        page.locator('button[ng-click*="loadMore"]'),

        # Text fallback. The real text is "Load more results..." not just "Load More".
        page.get_by_role("button", name=re.compile(r"Load\s+more\s+results", re.I)),
        page.locator("button").filter(has_text=re.compile(r"Load\s+more\s+results", re.I)),
        page.locator(".btn.btn-default").filter(has_text=re.compile(r"Load\s+more", re.I)),

        # Final broad fallbacks.
        page.get_by_text(re.compile(r"Load\s+more\s+results", re.I)),
        page.locator("[role='button']").filter(has_text=re.compile(r"Load\s+more", re.I)),
    ]

    for locator in candidates:
        try:
            count = locator.count()
        except Exception:
            continue

        for i in range(min(count, 5)):
            el = locator.nth(i)
            try:
                if el.is_visible(timeout=1000) and el.is_enabled(timeout=1000):
                    return el
            except Exception:
                continue

    return None


def has_visible_load_more(page) -> bool:
    return get_load_more_button(page) is not None


def click_load_more_once(page) -> bool:
    """
    Scroll to and click Load More once.
    Returns True if clicked, False if no visible Load More button was found.
    """
    # The button is often near the bottom, so scroll first.
    try:
        page.mouse.wheel(0, 2500)
        maybe_wait(page, 0.4)
    except Exception:
        pass

    btn = get_load_more_button(page)
    if btn is None:
        return False

    before_count = count_visible_job_links(page)

    try:
        btn.scroll_into_view_if_needed(timeout=5000)
    except Exception:
        pass

    clicked = False

    # Normal click first.
    try:
        btn.click(timeout=10000)
        clicked = True
    except Exception:
        # Force click fallback for sticky overlays or weird 12twenty layouts.
        try:
            btn.click(timeout=10000, force=True)
            clicked = True
        except Exception:
            # JavaScript click fallback.
            try:
                btn.evaluate("(el) => el.click()")
                clicked = True
            except Exception:
                clicked = False

    if not clicked:
        return False

    # Wait until more links appear, or at least give 12twenty time to load.
    try:
        page.wait_for_function(
            """(before) => {
                const root = document.querySelector('#jobPostingsContent') || document.body;
                const links = [...root.querySelectorAll('a')]
                  .filter(a => (a.innerText || '').trim() && (a.getAttribute('href') || '').includes('jobPostings'));
                return links.length > before;
            }""",
            arg=before_count,
            timeout=10000,
        )
    except Exception:
        maybe_wait(page, 2.0)

    return True

RELATIVE_AGE_PATTERN = re.compile(
    r"\b(?:(?:about|over|more\s+than|almost|less\s+than)\s+)?"
    r"(?P<amount>\d+\+?|an?|one)\s+"
    r"(?P<unit>minute|hour|day|week|month|year)s?\s+ago\b"
    r"|\b(?P<day_word>today|yesterday)\b",
    re.IGNORECASE,
)


def extract_relative_age_text(value) -> str:
    """Extract visible listing age text such as '5 months ago' from a row."""
    match = RELATIVE_AGE_PATTERN.search(clean_text(value))
    return clean_text(match.group(0)) if match else ""


def parse_relative_age_months(value) -> Optional[float]:
    """Convert a visible relative age to approximate months for safety checks."""
    age_text = extract_relative_age_text(value)
    if not age_text:
        return None

    match = RELATIVE_AGE_PATTERN.search(age_text)
    if not match:
        return None
    if match.group("day_word"):
        return 0.0

    amount_text = clean_text(match.group("amount")).casefold().rstrip("+")
    amount = 1 if amount_text in {"a", "an", "one"} else int(amount_text)
    unit = clean_text(match.group("unit")).casefold()

    if unit == "year":
        return float(amount * 12)
    if unit == "month":
        return float(amount)
    if unit == "week":
        return float(amount * 7 / 30.4375)
    if unit == "day":
        return float(amount / 30.4375)
    if unit == "hour":
        return float(amount / (24 * 30.4375))
    if unit == "minute":
        return float(amount / (24 * 60 * 30.4375))
    return None


def listing_eligibility(
    record: dict,
    duplicate_context: bool,
    minimum_duplicate_age_months: int = DUPLICATE_MIN_AGE_MONTHS,
) -> tuple[bool, str]:
    """Apply the closed badge and duplicate-age rules to one listing record."""
    if not record.get("application_closed"):
        return False, "skipped - Application Closed badge not present"

    if not duplicate_context:
        return True, "eligible - single exact-title listing is closed"

    age_months = record.get("age_months")
    if age_months is None:
        return False, "skipped - duplicate relative age unavailable"
    if age_months < minimum_duplicate_age_months:
        age_text = record.get("relative_age_text") or "unknown age"
        return (
            False,
            f"skipped - duplicate is newer than {minimum_duplicate_age_months} months "
            f"({age_text})",
        )
    return True, f"eligible - closed duplicate aged {record.get('relative_age_text')}"


def collect_visible_matching_job_links_only(page, job_title: str) -> List[dict]:
    """
    Collect matching job links from currently loaded/visible listings only.
    Exact matches are preferred. If exact matches exist, partial matches are ignored.
    """
    job_title_clean = clean_text(job_title)
    target_norm = normalize_key(job_title_clean)

    try:
        page.locator("#jobPostingsContent").wait_for(state="visible", timeout=20000)
    except PlaywrightTimeoutError:
        pass

    raw_records = page.locator("#jobPostingsContent a").evaluate_all(
        r"""anchors => anchors.map(anchor => {
          const href = anchor.getAttribute('href') || '';
          const text = (anchor.innerText || '').replace(/\s+/g, ' ').trim();
          if (!href.includes('jobPostings') || !text) return null;

          const row = anchor.closest('tr') || anchor.closest('li') ||
            anchor.closest('.panel') || anchor.parentElement;
          const closedBadges = row
            ? [...row.querySelectorAll('span.badge.application-closed')]
            : [];
          const applicationClosed = closedBadges.some(badge =>
            (badge.innerText || '').replace(/\s+/g, ' ').trim().toLowerCase() ===
              'application closed'
          );

          return {
            text,
            href,
            application_closed: applicationClosed,
            badge_text: closedBadges.map(badge =>
              (badge.innerText || '').replace(/\s+/g, ' ').trim()
            ).join(' | '),
            row_text: (row?.innerText || '').replace(/\s+/g, ' ').trim()
          };
        }).filter(Boolean)"""
    )

    deduped: Dict[str, dict] = {}
    for record in raw_records:
        href = make_absolute_url(record.get("href", ""))
        text = clean_text(record.get("text", ""))
        if not href or not text:
            continue

        row_text = clean_text(record.get("row_text", ""))
        relative_age_text = extract_relative_age_text(row_text)
        item = {
            "text": text,
            "href": href,
            "application_closed": bool(record.get("application_closed")),
            "badge_text": clean_text(record.get("badge_text", "")),
            "row_text": row_text,
            "relative_age_text": relative_age_text,
            "age_months": parse_relative_age_months(relative_age_text),
            "match_type": "",
        }

        existing = deduped.get(href)
        if existing is None or len(item["row_text"]) > len(existing["row_text"]):
            deduped[href] = item
        elif item["application_closed"]:
            existing["application_closed"] = True
            existing["badge_text"] = item["badge_text"]

    exact_matches = []
    partial_matches = []
    for item in deduped.values():
        text_norm = normalize_key(item["text"])
        if text_norm == target_norm:
            item["match_type"] = "exact"
            exact_matches.append(item)
        elif target_norm in text_norm or text_norm in target_norm:
            item["match_type"] = "partial"
            partial_matches.append(item)

    return exact_matches if exact_matches else partial_matches



def collect_matching_job_links(page, job_title: str, max_load_more: int = 2) -> tuple[List[dict], dict]:
    """
    V12 Load More behavior:
    - Search currently visible listings.
    - If matches are found but Load More exists, click Load More too so hidden duplicates can be found.
    - If no match is found, click Load More and search again.
    - Repeat up to max_load_more clicks.
    - If max_load_more is reached and Load More is still visible, log a warning.
    """
    load_more_info = {
        "load_more_clicks": 0,
        "load_more_available_after_found": False,
        "load_more_warning": "",
    }

    matches = collect_visible_matching_job_links_only(page, job_title)
    found_at_least_once = bool(matches)

    while load_more_info["load_more_clicks"] < max_load_more:
        if not has_visible_load_more(page):
            break

        if found_at_least_once:
            print(
                f"Clicked Load More ({load_more_info['load_more_clicks'] + 1}/{max_load_more}) "
                f"to check for hidden duplicate matches."
            )
        else:
            print(
                f"Clicked Load More ({load_more_info['load_more_clicks'] + 1}/{max_load_more}) "
                f"because no job match was visible."
            )

        clicked = click_load_more_once(page)
        if not clicked:
            break

        load_more_info["load_more_clicks"] += 1

        matches = collect_visible_matching_job_links_only(page, job_title)
        if matches:
            found_at_least_once = True

    # Final collection after all allowed Load More clicks.
    matches = collect_visible_matching_job_links_only(page, job_title)

    if matches:
        if has_visible_load_more(page):
            load_more_info["load_more_available_after_found"] = True
            load_more_info["load_more_warning"] = (
                "POSSIBLE HIDDEN DUPLICATES: matching job title was found, "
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
        f"{load_more_info['load_more_clicks']} time(s): {job_title}"
    )

def job_detail_url_to_edit_url(href: str) -> str:
    """Convert a job detail URL into 12twenty's confirmed direct /edit/ route."""
    url = make_absolute_url(href)
    if not url:
        return ""

    without_query = url.split("?", 1)[0].rstrip("/")
    if without_query.casefold().endswith("/edit"):
        return without_query + "/"
    return without_query + "/edit/"


def get_active_job_edit_form(page, timeout_ms: int = 20000):
    """Return the newest visible job form after an Angular route transition."""
    form = page.locator("#edit-job-posting-page:visible").last
    form.wait_for(state="visible", timeout=timeout_ms)
    form.locator("tt-entity-visibility-input").first.wait_for(
        state="visible", timeout=timeout_ms
    )
    return form


def click_edit(page):
    exact_edit = re.compile(r"^\s*Edit\s*$", re.I)
    candidates = [
        page.locator("div.entity-detail-alerts-container a").filter(has_text=exact_edit),
        page.get_by_role("link", name=exact_edit),
        page.get_by_text("Edit", exact=True),
    ]
    last_error = None

    for candidate in candidates:
        try:
            count = candidate.count()
        except Exception as exc:
            last_error = exc
            continue

        for index in range(count):
            try:
                edit = candidate.nth(index)
                if not edit.is_visible(timeout=1000):
                    continue
                edit.click(timeout=20000)
                return get_active_job_edit_form(page)
            except Exception as exc:
                last_error = exc

    raise EditSaveError(
        f"Could not open the job posting with the visible Edit link. Last error: {repr(last_error)}"
    )


def open_job_edit_page(page, href: str):
    """Try the direct edit URL twice, then fall back to the posting's Edit link."""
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
        maybe_wait(page, 1.0)
        return click_edit(page)
    except Exception as fallback_error:
        raise EditSaveError(
            "Could not open the job edit page by direct /edit URL or Edit fallback. "
            f"Direct errors: {' | '.join(direct_errors)}. "
            f"Fallback error: {repr(fallback_error)}. "
            f"Detail URL: {detail_url}. Edit URL: {edit_url}"
        ) from fallback_error


def get_web_current_tags_on_edit_page(page, form=None) -> str:
    form = form or get_active_job_edit_form(page)
    visibility = form.locator("tt-entity-visibility-input").first
    visibility.wait_for(state="visible", timeout=20000)
    button = visibility.locator("button").first
    button.wait_for(state="visible", timeout=20000)
    return clean_text(button.inner_text(timeout=10000))


def open_tag_dropdown_and_filter_past(page, form=None):
    form = form or get_active_job_edit_form(page)
    visibility = form.locator("tt-entity-visibility-input").first
    visibility.wait_for(state="visible", timeout=20000)

    button = visibility.locator("button").first
    button.click()
    maybe_wait(page, 0.5)

    filter_input = visibility.locator("li.filter input").first

    try:
        filter_input.wait_for(state="visible", timeout=10000)
    except PlaywrightTimeoutError:
        filter_input = visibility.get_by_label("Filter options").first
        filter_input.wait_for(state="visible", timeout=10000)

    filter_input.fill("past")
    maybe_wait(page, 0.5)


def select_past_tag(page, tag: str, form=None):
    form = form or get_active_job_edit_form(page)
    visibility = form.locator("tt-entity-visibility-input").first

    checkbox = visibility.get_by_label(tag, exact=True)
    if checkbox.count() > 0:
        try:
            checkbox.first.check(force=True, timeout=5000)
            return
        except Exception:
            pass

    checkbox = visibility.get_by_label(re.compile(re.escape(tag), re.IGNORECASE))
    if checkbox.count() > 0:
        try:
            checkbox.first.check(force=True, timeout=5000)
            return
        except Exception:
            pass

    label = visibility.locator("label").filter(has_text=re.compile(re.escape(tag), re.IGNORECASE))
    if label.count() > 0:
        input_box = label.first.locator("input[type='checkbox']")
        if input_box.count() > 0:
            input_box.first.check(force=True, timeout=5000)
            return

        click_first_visible(label, tag, timeout_ms=10000)
        return

    partial = " ".join(tag.split()[:2])
    label = visibility.locator("label").filter(has_text=re.compile(re.escape(partial), re.IGNORECASE))
    if label.count() > 0:
        input_box = label.first.locator("input[type='checkbox']")
        if input_box.count() > 0:
            input_box.first.check(force=True, timeout=5000)
            return
        click_first_visible(label, partial, timeout_ms=10000)
        return

    raise EditSaveError(f"Could not find checkbox/label for tag: {tag}")


def click_save(page, form=None):
    """Click only the confirmed Save control in the active job edit form."""
    form = form or get_active_job_edit_form(page)
    try:
        page.keyboard.press("Escape")
    except Exception:
        pass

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
                if not button.is_visible(timeout=1000):
                    continue
                if not button.is_enabled(timeout=1000):
                    continue
                button.scroll_into_view_if_needed(timeout=3000)
                button.click(timeout=15000)
                maybe_wait(page, 3.0)
                return
            except Exception as exc:
                last_error = exc

    raise EditSaveError(
        "Could not click the confirmed job Save button "
        "button[tt-click='editPostingCtrl.saveDraft()']. "
        f"Last error: {repr(last_error)}"
    )


def process_duplicate_listing(page, href: str, required_tags: List[str], live: bool, duplicate_number: int, total_duplicates: int) -> dict:
    detail = {
        "duplicate_number": duplicate_number,
        "total_duplicates": total_duplicates,
        "href": href,
        "web_current_tags": "",
        "missing_tags": "",
        "status": "",
        "error": "",
    }

    last_error = None

    for attempt in range(1, 3):
        try:
            if attempt > 1:
                print(
                    f"    Retry attempt {attempt}/2 for duplicate "
                    f"{duplicate_number}/{total_duplicates}..."
                )
                maybe_wait(page, 1.0)

            form = open_job_edit_page(page, href)
            web_current_tags = get_web_current_tags_on_edit_page(page, form)
            missing_tags = past_tags_missing_from_web(required_tags, web_current_tags)

            detail["web_current_tags"] = web_current_tags
            detail["missing_tags"] = ", ".join(missing_tags)

            print(f"  Duplicate {duplicate_number}/{total_duplicates}")
            print(f"    Web current tags: {web_current_tags}")
            print(f"    Missing Past tags: {detail['missing_tags'] or '(none)'}")

            if not missing_tags:
                detail["status"] = "already had required Past tags"
                return detail

            if not live:
                detail["status"] = "dry run - would update this duplicate"
                return detail

            open_tag_dropdown_and_filter_past(page, form)

            for tag in missing_tags:
                select_past_tag(page, tag, form)
                maybe_wait(page, 0.3)

            click_save(page, form)
            detail["status"] = "updated and saved"
            return detail

        except Exception as exc:
            last_error = exc
            if attempt < 2:
                continue

    detail["status"] = "error on duplicate"
    detail["error"] = repr(last_error)
    print(
        f"    ERROR on duplicate {duplicate_number}/{total_duplicates}: "
        f"{detail['error']}"
    )
    return detail


def build_base_result(row: dict, live: bool) -> dict:
    company = row["company"]
    job_title = row["job_title"]
    student_groups = row.get("student_groups", "")
    required_tags = row.get("tags_to_add_list", [])

    return {
        "excel_row_number": row.get("excel_row_number", ""),
        "company": company,
        "job_title": job_title,
        "student_groups_from_excel": student_groups,
        "mapped_source_tags": row.get("mapped_source_tags", ""),
        "unmapped_source_tags": row.get("unmapped_source_tags", ""),
        "tags_to_add": ", ".join(required_tags),
        "ambiguous_duplicate_conflict": row.get("ambiguous_duplicate_conflict", False),
        "conflict_group_details": row.get("conflict_group_details", ""),
        "mode": "LIVE" if live else "DRY_RUN",
        "duplicates_found": "",
        "duplicate_age_rule_applied": "",
        "eligible_closed_listings": "",
        "listings_skipped_not_closed": "",
        "duplicates_skipped_too_recent": "",
        "duplicates_skipped_unknown_age": "",
        "load_more_clicks": "",
        "load_more_warning": "",
        "duplicates_updated": "",
        "duplicates_already_complete": "",
        "duplicates_with_errors": "",
        "duplicate_details": "",
        "result_status": "",
        "excel_status_after": "",
        "error": "",
    }


def process_one_row_on_current_company(page, row: dict, live: bool, max_load_more: int = 2) -> dict:
    """
    Process one row assuming the browser is already on that company's
    OCI and Job Listings page.

    This is the V11 speedup: the main loop searches the company only when the
    company changes, then reuses the same company profile URL for consecutive
    rows from the same company.
    """
    job_title = row["job_title"]
    student_groups = row.get("student_groups", "")
    required_tags = row.get("tags_to_add_list", [])

    result = build_base_result(row, live)

    if row.get("ambiguous_duplicate_conflict"):
        result["result_status"] = "skipped - ambiguous duplicate tag conflict"
        result["excel_status_after"] = "Not completed"
        return result

    if not required_tags:
        if has_any_past_tag(student_groups):
            result["result_status"] = "already completed based on Excel Student Groups"
            result["excel_status_after"] = "Completed"
        else:
            result["result_status"] = "skipped - no required Past tag from hardcoded mapping"
            result["excel_status_after"] = "Not completed"
        return result

    matches, load_more_info = collect_matching_job_links(page, job_title, max_load_more=max_load_more)

    result["load_more_clicks"] = load_more_info.get("load_more_clicks", 0)
    result["load_more_warning"] = load_more_info.get("load_more_warning", "")

    if result["load_more_warning"]:
        print("WARNING: " + result["load_more_warning"])

    print(f"Matching job listings found: {len(matches)}")
    duplicate_context = (
        len(matches) > 1
        or bool(load_more_info.get("load_more_available_after_found"))
    )
    result["duplicate_age_rule_applied"] = duplicate_context

    eligible_matches = []
    duplicate_details = []
    skipped_not_closed = 0
    skipped_too_recent = 0
    skipped_unknown_age = 0

    for source_index, match in enumerate(matches, start=1):
        eligible, eligibility_reason = listing_eligibility(
            match, duplicate_context=duplicate_context
        )
        match["source_index"] = source_index
        match["eligibility_reason"] = eligibility_reason

        print(
            f"  Match {source_index}: {match['text']} [{match['match_type']}] | "
            f"closed={'yes' if match.get('application_closed') else 'no'} | "
            f"age={match.get('relative_age_text') or '(unavailable)'} | "
            f"{eligibility_reason}"
        )

        if eligible:
            eligible_matches.append(match)
            continue

        if not match.get("application_closed"):
            skipped_not_closed += 1
        elif match.get("age_months") is None:
            skipped_unknown_age += 1
        else:
            skipped_too_recent += 1

        duplicate_details.append({
            "duplicate_number": source_index,
            "total_duplicates": len(matches),
            "href": match.get("href", ""),
            "web_current_tags": "",
            "missing_tags": "",
            "status": eligibility_reason,
            "error": "",
            "application_closed": bool(match.get("application_closed")),
            "relative_age_text": match.get("relative_age_text", ""),
            "eligibility_reason": eligibility_reason,
        })

    result["duplicates_found"] = len(matches)
    result["eligible_closed_listings"] = len(eligible_matches)
    result["listings_skipped_not_closed"] = skipped_not_closed
    result["duplicates_skipped_too_recent"] = skipped_too_recent
    result["duplicates_skipped_unknown_age"] = skipped_unknown_age

    if not eligible_matches:
        result["duplicate_details"] = " || ".join(
            f"#{d['duplicate_number']}/{d['total_duplicates']} {d['status']}; "
            f"closed={d['application_closed']}; "
            f"age={d['relative_age_text'] or '(unavailable)'}; url={d['href']}"
            for d in duplicate_details
        )
        result["result_status"] = (
            "skipped - no eligible Application Closed listing after duplicate age guard"
            if live
            else "dry run - no eligible Application Closed listing after duplicate age guard"
        )
        result["excel_status_after"] = row.get("status_before", "")
        return result

    updated = 0
    already_complete = 0
    errors = 0
    would_update = 0

    for match in eligible_matches:
        detail = process_duplicate_listing(
            page=page,
            href=match["href"],
            required_tags=required_tags,
            live=live,
            duplicate_number=match["source_index"],
            total_duplicates=len(matches),
        )
        detail["matched_text"] = match["text"]
        detail["match_type"] = match["match_type"]
        detail["application_closed"] = bool(match.get("application_closed"))
        detail["relative_age_text"] = match.get("relative_age_text", "")
        detail["eligibility_reason"] = match.get("eligibility_reason", "")
        duplicate_details.append(detail)

        status = detail.get("status", "")

        if status == "updated and saved":
            updated += 1
        elif status == "already had required Past tags":
            already_complete += 1
        elif status == "dry run - would update this duplicate":
            would_update += 1
        elif "error" in status:
            errors += 1

    result["duplicates_updated"] = updated
    result["duplicates_already_complete"] = already_complete
    result["duplicates_with_errors"] = errors

    summary_bits = []
    for d in duplicate_details:
        summary_bits.append(
            f"#{d['duplicate_number']}/{d['total_duplicates']} "
            f"{d.get('status', '')}; "
            f"closed={d.get('application_closed', False)}; "
            f"age={d.get('relative_age_text', '') or '(unavailable)'}; "
            f"eligibility={d.get('eligibility_reason', '')}; "
            f"missing=[{d.get('missing_tags', '')}]; "
            f"url={d.get('href', '')}; "
            f"error={d.get('error', '')}"
        )
    result["duplicate_details"] = " || ".join(summary_bits)

    if live:
        if updated > 0 or (
            already_complete == len(eligible_matches) and errors == 0
        ):
            result["result_status"] = (
                f"completed - matches found {len(matches)}, eligible closed "
                f"{len(eligible_matches)}, updated {updated}, already complete "
                f"{already_complete}, safely skipped {len(matches) - len(eligible_matches)}, "
                f"errors {errors}"
            )
            result["excel_status_after"] = "Completed"
        else:
            result["result_status"] = (
                f"error - listings found but none completed; duplicates found {len(matches)}, "
                f"updated {updated}, already complete {already_complete}, errors {errors}"
            )
            result["excel_status_after"] = row.get("status_before", "")
    else:
        result["result_status"] = (
            f"dry run - matches found {len(matches)}, eligible closed "
            f"{len(eligible_matches)}, would update {would_update}, already complete "
            f"{already_complete}, safely skipped {len(matches) - len(eligible_matches)}, "
            f"errors {errors}"
        )
        result["excel_status_after"] = row.get("status_before", "")

    return result


def process_one_row(page, row: dict, live: bool, max_load_more: int = 2) -> dict:
    """
    Original row-by-row behavior kept for fallback/reference:
    search company, open OCI and Job Listings, then process the row.
    """
    find_and_click_company(page, row["company"])
    open_oci_job_listings(page)
    return process_one_row_on_current_company(page, row, live=live, max_load_more=max_load_more)

def write_csv_log(rows: List[dict], output_dir: Path, prefix: str = "past_tags_job_listings_v14_closed_guard_log") -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = output_dir / f"{prefix}_{timestamp}.csv"

    fieldnames = [
        "excel_row_number",
        "company",
        "job_title",
        "student_groups_from_excel",
        "mapped_source_tags",
        "unmapped_source_tags",
        "tags_to_add",
        "ambiguous_duplicate_conflict",
        "conflict_group_details",
        "mode",
        "duplicates_found",
        "duplicate_age_rule_applied",
        "eligible_closed_listings",
        "listings_skipped_not_closed",
        "duplicates_skipped_too_recent",
        "duplicates_skipped_unknown_age",
        "load_more_clicks",
        "load_more_warning",
        "duplicates_updated",
        "duplicates_already_complete",
        "duplicates_with_errors",
        "result_status",
        "excel_status_after",
        "error",
        "duplicate_details",
    ]

    with log_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in fieldnames})

    return log_path


def write_manual_review_txt(rows: List[dict], output_dir: Path, prefix: str = "past_tags_job_listings_v14_closed_guard_manual_review") -> Optional[Path]:
    """
    Only create a manual-review TXT for real problems or warnings.

    V7 bug fixed:
    V7 checked whether the word "error" appeared anywhere in result_status.
    Successful rows say "errors 0", so V7 incorrectly treated successful rows
    as manual-review items. V8 checks actual failure statuses and actual
    duplicate error counts instead.
    """
    manual = []
    for row in rows:
        status = clean_text(row.get("result_status", "")).casefold()
        error = clean_text(row.get("error", ""))
        load_more_warning = clean_text(row.get("load_more_warning", ""))
        unmapped_source_tags = clean_text(row.get("unmapped_source_tags", ""))

        try:
            duplicate_error_count = int(row.get("duplicates_with_errors") or 0)
        except Exception:
            duplicate_error_count = 0

        needs_review = (
            status.startswith("not found")
            or status.startswith("error")
            or status.startswith("skipped")
            or bool(error)
            or duplicate_error_count > 0
            or bool(load_more_warning)
            or bool(unmapped_source_tags)
        )

        if needs_review:
            manual.append(row)

    if not manual:
        return None

    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    txt_path = output_dir / f"{prefix}_{timestamp}.txt"

    with txt_path.open("w", encoding="utf-8") as f:
        f.write("12twenty listings needing manual review - V14 closed-listing guard\n")
        f.write("=" * 75 + "\n\n")

        for row in manual:
            f.write(f"Excel row: {row.get('excel_row_number', '')}\n")
            f.write(f"Company: {row.get('company', '')}\n")
            f.write(f"Job Title: {row.get('job_title', '')}\n")
            f.write(f"Student Groups: {row.get('student_groups_from_excel', '')}\n")
            f.write(f"Mapped Source Tags: {row.get('mapped_source_tags', '')}\n")
            f.write(f"Unmapped Source Tags: {row.get('unmapped_source_tags', '')}\n")
            f.write(f"Tags to Add: {row.get('tags_to_add', '')}\n")
            if row.get("conflict_group_details"):
                f.write(f"Conflict Details: {row.get('conflict_group_details')}\n")
            f.write(f"Result: {row.get('result_status', '')}\n")
            f.write(f"Duplicates Found: {row.get('duplicates_found', '')}\n")
            f.write(f"Duplicate Age Rule Applied: {row.get('duplicate_age_rule_applied', '')}\n")
            f.write(f"Eligible Closed Listings: {row.get('eligible_closed_listings', '')}\n")
            f.write(f"Skipped Not Closed: {row.get('listings_skipped_not_closed', '')}\n")
            f.write(f"Skipped Too Recent: {row.get('duplicates_skipped_too_recent', '')}\n")
            f.write(f"Skipped Unknown Age: {row.get('duplicates_skipped_unknown_age', '')}\n")
            f.write(f"Load More Clicks: {row.get('load_more_clicks', '')}\n")
            if row.get("load_more_warning"):
                f.write(f"Load More Warning: {row.get('load_more_warning')}\n")
            f.write(f"Duplicate Details: {row.get('duplicate_details', '')}\n")
            if row.get("error"):
                f.write(f"Error: {row.get('error')}\n")
            f.write("-" * 75 + "\n\n")

    return txt_path


def parse_args():
    app_dir = Path(__file__).resolve().parents[2]
    default_excel = str(app_dir / "library" / "excels" / "Sample - Past Data Tags.xlsx")
    default_log_dir = str(app_dir / "run_logs")

    parser = argparse.ArgumentParser(description="Automate Past tags in closed 12twenty job postings using exact company/title matching, a two-month duplicate-age guard, duplicate-safe Load More scanning, direct edit URLs, retry handling, and safe Excel updates.")
    parser.add_argument("--excel", default=default_excel, help="Path to main postings Excel file.")
    parser.add_argument("--sheet", default=None, help="Main Excel sheet name. Default: first sheet.")
    parser.add_argument("--company-col", default="Company Name", help="Company column header. Default: Company Name")
    parser.add_argument("--job-col", default="Job Title", help="Job title column header. Default: Job Title")
    parser.add_argument("--job-col-occurrence", type=int, default=1, help="Which duplicate Job Title header to use. Default: 1")
    parser.add_argument("--student-groups-col", default="Student Groups", help="Student Groups column header. Default: Student Groups")
    parser.add_argument("--status-col", default="Status", help="Status column header. Default: Status")
    parser.add_argument("--notes-col", default="Automation Notes", help="Notes column to add/use in live mode.")
    parser.add_argument("--last-attempt-col", default="Last Automation Attempt", help="Timestamp column to add/use in live mode.")
    parser.add_argument("--status-filter", default="Not completed", help="Only process this Status. Use 'all' to process all rows.")
    parser.add_argument("--max-rows", type=int, default=5, help="How many rows to process. Default: 5. Use 0 for all matching rows.")
    parser.add_argument("--max-load-more", type=int, default=2, help="Option 2 behavior: click Load More this many times only if no job match is visible. Default: 2.")
    parser.add_argument("--live", action="store_true", help="Actually add tags, save on 12twenty, and update Excel.")
    parser.add_argument("--no-update-excel", action="store_true", help="Do not update Excel even in live mode; only write logs.")
    parser.add_argument("--cdp-url", default="http://localhost:9222", help="Chrome remote debugging URL.")
    parser.add_argument("--log-dir", default=default_log_dir, help="Folder where CSV/TXT logs will be saved.")
    parser.add_argument("--stop-file", default=str(Path.home() / "Desktop" / "12twenty_stop_requested.txt"), help="Create this file to safely stop before the next Excel row.")
    parser.add_argument("--no-reuse-company", action="store_true", help="Disable V11 speedup and search the company for every row like V8.")
    return parser.parse_args()


def main():
    args = parse_args()
    excel_path = Path(args.excel).expanduser()
    log_dir = Path(args.log_dir).expanduser()
    stop_file = Path(args.stop_file).expanduser()

    if not excel_path.exists():
        raise FileNotFoundError(f"Main Excel file not found: {excel_path}")

    # An old request should not stop a brand-new manager run immediately.
    try:
        if stop_file.exists():
            stop_file.unlink()
            print(f"Cleared old safe-stop file: {stop_file}")
    except Exception:
        pass

    update_excel = bool(args.live and not args.no_update_excel)

    wb = load_workbook(excel_path)
    ws = wb[args.sheet] if args.sheet else wb[wb.sheetnames[0]]

    cols = find_main_header_columns(ws, args)

    if update_excel:
        cols = ensure_optional_columns(ws, cols, args)

        backup_dir = excel_path.parent / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)

        backup_path = backup_dir / (
            excel_path.stem + "_BACKUP_BEFORE_AUTOMATION_" + datetime.now().strftime("%Y%m%d_%H%M%S") + excel_path.suffix
        )

        shutil.copy2(excel_path, backup_path)
        print(f"Backup created: {backup_path}")

        save_workbook_or_stop(wb, excel_path)

    rows = load_rows(ws, cols, args)

    mode = "LIVE - WILL SAVE 12TWENTY CHANGES" if args.live else "DRY RUN - WILL NOT SAVE 12TWENTY CHANGES"
    excel_mode = "Excel updates ON" if update_excel else "Excel updates OFF"

    print("=" * 80)
    print("12twenty Job Postings Past Tags Automation - V14 Closed Listing Guard")
    print(f"Mode: {mode}")
    print(f"{excel_mode}")
    print(f"Main Excel file: {excel_path}")
    print(f"Status filter: {args.status_filter}")
    print(f"Rows selected this run: {len(rows)}")
    print(f"Max Load More clicks if no visible match: {args.max_load_more}")
    print(f"Same-company reuse: {'OFF' if args.no_reuse_company else 'ON'}")
    print(f"Hardcoded mapping entries: {len(RAW_STUDENT_GROUP_TO_PAST_TAGS)}")
    print(f"Safe stop file: {stop_file}")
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
                print("\nSAFE STOP requested.")
                print("Stopping before the next Excel row; completed work and logs are preserved.")
                break

            excel_row_number = row.get("excel_row_number", "")
            company = row.get("company", "")
            job_title = row.get("job_title", "")
            tags_to_add = row.get("tags_to_add", "")

            print("\n" + "-" * 80)
            print(f"Excel row {excel_row_number}: {company} | {job_title}")
            print(f"Student Groups from Excel: {row.get('student_groups', '')}")
            print(f"Mapped source tags: {row.get('mapped_source_tags', '') or '(none)'}")
            print(f"Unmapped source tags: {row.get('unmapped_source_tags', '') or '(none)'}")
            print(f"Required Past tags from hardcoded mapping: {tags_to_add or '(none)'}")

            try:
                if args.no_reuse_company:
                    result = process_one_row(page, row, live=args.live, max_load_more=args.max_load_more)
                else:
                    # V11 speedup:
                    # For consecutive rows with the same company, do not search the company again.
                    # Instead, return to the already-found company profile URL and open OCI and Job Listings.
                    if row_needs_website_navigation(row):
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
                        page, row, live=args.live, max_load_more=args.max_load_more
                    )

                print(f"Result: {result['result_status']}")

                if update_excel:
                    status = result["result_status"].casefold()

                    if result["excel_status_after"] == "Completed":
                        update_excel_row(
                            wb, ws, excel_path, cols, excel_row_number,
                            "Completed",
                            result["result_status"]
                            + (" | " + result.get("load_more_warning", "") if result.get("load_more_warning") else "")
                            + " | " + result.get("duplicate_details", "")
                        )

                    elif "skipped" in status:
                        note = result["result_status"]
                        if result.get("conflict_group_details"):
                            note += " | " + result.get("conflict_group_details", "")
                        if result.get("unmapped_source_tags"):
                            note += f" | Unmapped: {result.get('unmapped_source_tags', '')}"
                        update_excel_row(
                            wb, ws, excel_path, cols, excel_row_number,
                            None,
                            note
                        )

                    elif "error" in status:
                        update_excel_row(
                            wb, ws, excel_path, cols, excel_row_number,
                            None,
                            result["result_status"] + " | " + result.get("duplicate_details", "")
                        )

            except NotFoundError as e:
                result = {
                    "excel_row_number": excel_row_number,
                    "company": company,
                    "job_title": job_title,
                    "student_groups_from_excel": row.get("student_groups", ""),
                    "mapped_source_tags": row.get("mapped_source_tags", ""),
                    "unmapped_source_tags": row.get("unmapped_source_tags", ""),
                    "tags_to_add": tags_to_add,
                    "ambiguous_duplicate_conflict": row.get("ambiguous_duplicate_conflict", False),
                    "conflict_group_details": row.get("conflict_group_details", ""),
                    "mode": "LIVE" if args.live else "DRY_RUN",
                    "duplicates_found": 0,
                    "load_more_clicks": "",
                    "load_more_warning": "",
                    "duplicates_updated": 0,
                    "duplicates_already_complete": 0,
                    "duplicates_with_errors": 0,
                    "duplicate_details": "",
                    "result_status": "not found",
                    "excel_status_after": "NOT FOUND" if update_excel else row.get("status_before", ""),
                    "error": str(e),
                }
                print(f"Result: not found - {str(e)}")

                if update_excel:
                    update_excel_row(wb, ws, excel_path, cols, excel_row_number, "NOT FOUND", str(e))

                try:
                    page.goto(COMPANIES_URL)
                    maybe_wait(page, 1.5)
                except Exception:
                    pass

            except Exception as e:
                result = {
                    "excel_row_number": excel_row_number,
                    "company": company,
                    "job_title": job_title,
                    "student_groups_from_excel": row.get("student_groups", ""),
                    "mapped_source_tags": row.get("mapped_source_tags", ""),
                    "unmapped_source_tags": row.get("unmapped_source_tags", ""),
                    "tags_to_add": tags_to_add,
                    "ambiguous_duplicate_conflict": row.get("ambiguous_duplicate_conflict", False),
                    "conflict_group_details": row.get("conflict_group_details", ""),
                    "mode": "LIVE" if args.live else "DRY_RUN",
                    "duplicates_found": "",
                    "load_more_clicks": "",
                    "load_more_warning": "",
                    "duplicates_updated": "",
                    "duplicates_already_complete": "",
                    "duplicates_with_errors": "",
                    "duplicate_details": "",
                    "result_status": "error - left as Not completed",
                    "excel_status_after": row.get("status_before", ""),
                    "error": repr(e),
                }
                print(f"Result: error - {repr(e)}")

                if update_excel:
                    update_excel_row(
                        wb, ws, excel_path, cols, excel_row_number,
                        None,
                        "Automation error: " + repr(e)
                    )

                try:
                    page.goto(COMPANIES_URL)
                    maybe_wait(page, 1.5)
                except Exception:
                    pass

            results.append(result)

    csv_path = write_csv_log(results, log_dir)
    txt_path = write_manual_review_txt(results, log_dir)

    print("\n" + "=" * 80)
    print("Done.")
    print(f"Full CSV log saved to: {csv_path}")
    if txt_path:
        print(f"Manual-review TXT saved to: {txt_path}")
    else:
        print("No manual-review TXT needed; no failures/skips were logged.")
    print("=" * 80)


if __name__ == "__main__":
    main()
