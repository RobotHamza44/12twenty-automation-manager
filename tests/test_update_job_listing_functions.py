import importlib.util
import sys
import types
import unittest
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook


SCRIPT_PATH = (
    Path(__file__).resolve().parents[1]
    / "library"
    / "scripts"
    / "UpdateJobListingFunctions.py"
)


playwright_module = types.ModuleType("playwright")
sync_api_module = types.ModuleType("playwright.sync_api")
sync_api_module.TimeoutError = RuntimeError
sync_api_module.sync_playwright = lambda: None
try:
    import playwright.sync_api  # noqa: F401  (use the real package when installed)
except ImportError:
    sys.modules["playwright"] = playwright_module
    sys.modules["playwright.sync_api"] = sync_api_module

spec = importlib.util.spec_from_file_location("update_job_listing_functions", SCRIPT_PATH)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)


def args_for_rows(**overrides):
    values = {
        "company_col": "Company Name",
        "job_col": "Job Title",
        "function_col": "Final Function",
        "status_col": "Status",
        "automation_notes_col": "Automation Notes",
        "last_attempt_col": "Last Automation Attempt",
        "status_filter": "NOT COMPLETED",
        "max_rows": 0,
    }
    values.update(overrides)
    return SimpleNamespace(**values)


def workbook_with_rows(rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Final Functions"
    sheet.append(["Company Name", "Job Title", "Final Function", "Status"])
    for row in rows:
        sheet.append(row)
    return sheet


class RecordingLocator:
    def __init__(self, name, calls):
        self.name = name
        self.calls = calls
        self.first = self

    @property
    def last(self):
        self.calls.append(("last", self.name))
        return self

    def locator(self, selector):
        self.calls.append(("locator", self.name, selector))
        return RecordingLocator(f"{self.name} > {selector}", self.calls)

    def wait_for(self, **kwargs):
        self.calls.append(("wait_for", self.name, kwargs))


class RecordingPage:
    def __init__(self):
        self.calls = []

    def locator(self, selector):
        self.calls.append(("page_locator", selector))
        return RecordingLocator(selector, self.calls)


class UpdateJobListingFunctionsTests(unittest.TestCase):
    def test_active_edit_form_uses_last_visible_form_and_scoped_function_field(self):
        page = RecordingPage()

        form = module.get_active_job_edit_form(page)

        self.assertEqual(form.name, "#edit-job-posting-page:visible")
        self.assertIn(
            ("page_locator", "#edit-job-posting-page:visible"), page.calls
        )
        self.assertIn(("last", "#edit-job-posting-page:visible"), page.calls)
        self.assertIn(
            (
                "locator",
                "#edit-job-posting-page:visible",
                "select#FunctionIds",
            ),
            page.calls,
        )

    def test_direct_edit_url_drops_detail_query(self):
        href = "/jobPostings#/jobPostings/1000001?p=false"
        self.assertEqual(
            module.job_detail_url_to_edit_url(href),
            "https://your-school.admin.12twenty.com/jobPostings#/jobPostings/1000001/edit/",
        )

    def test_legal_services_excel_label_maps_to_live_option(self):
        self.assertEqual(
            module.resolve_website_function("Law/Legal Services"),
            "Law/Legal Service",
        )

    def test_status_filter_is_case_insensitive(self):
        sheet = workbook_with_rows(
            [
                ["Alpha", "Analyst", "Finance", "Not completed"],
                ["Beta", "Associate", "Finance", "Completed"],
            ]
        )
        args = args_for_rows()
        cols = module.find_main_header_columns(sheet, args)
        rows = module.load_rows(sheet, cols, args)
        self.assertEqual([row["company"] for row in rows], ["Alpha"])

    def test_conflict_is_detected_across_all_statuses(self):
        sheet = workbook_with_rows(
            [
                ["Alpha", "Analyst", "Finance", "Not completed"],
                ["Alpha", "Analyst", "Marketing", "Completed"],
            ]
        )
        args = args_for_rows()
        cols = module.find_main_header_columns(sheet, args)
        rows = module.load_rows(sheet, cols, args)
        self.assertEqual(len(rows), 1)
        self.assertTrue(rows[0]["duplicate_conflict"])
        self.assertIn("different Final Function", rows[0]["conflict_details"])

    def test_same_function_duplicate_is_not_a_conflict(self):
        sheet = workbook_with_rows(
            [
                ["Alpha", "Analyst", "Finance", "Not completed"],
                ["Alpha", "Analyst", "Finance", "Not completed"],
            ]
        )
        args = args_for_rows()
        cols = module.find_main_header_columns(sheet, args)
        rows = module.load_rows(sheet, cols, args)
        self.assertEqual(len(rows), 2)
        self.assertFalse(any(row["duplicate_conflict"] for row in rows))
        self.assertTrue(all(row["duplicate_group_size"] == 2 for row in rows))

    def test_title_matching_is_exact_after_normalization(self):
        records = [
            {"text": "Analyst - Corporate Development", "href": "one"},
            {"text": "Senior Analyst Corporate Development", "href": "two"},
        ]
        matches = module.exact_title_records(records, "Analyst Corporate Development")
        self.assertEqual([record["href"] for record in matches], ["one"])

    def test_load_more_stops_for_one_visible_closed_match(self):
        matches = [{"application_closed": True}]
        self.assertEqual(
            module.load_more_action(matches, False, True, 0, 5),
            "stop_match_found",
        )

    def test_load_more_searches_when_no_eligible_match_is_visible(self):
        self.assertEqual(
            module.load_more_action([], False, True, 0, 5),
            "load_for_match",
        )
        self.assertEqual(
            module.load_more_action(
                [{"application_closed": False}], False, True, 0, 5
            ),
            "load_for_match",
        )

    def test_load_more_finishes_expected_or_detected_duplicate_scan(self):
        one = [{"application_closed": True}]
        two = [{"application_closed": True}, {"application_closed": True}]
        self.assertEqual(
            module.load_more_action(one, True, True, 0, 5),
            "load_duplicates",
        )
        self.assertEqual(
            module.load_more_action(two, False, True, 0, 5),
            "load_duplicates",
        )

    def test_load_more_blocks_when_required_scan_reaches_limit(self):
        matches = [{"application_closed": True}, {"application_closed": True}]
        self.assertEqual(
            module.load_more_action(matches, False, True, 2, 2),
            "incomplete_duplicates",
        )


if __name__ == "__main__":
    unittest.main()
