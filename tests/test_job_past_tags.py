import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch


SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "library" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import AddStudentGroupPastDataTagsToJobListings as job_tags


class FakePage:
    def __init__(self):
        self.visited = []

    def goto(self, url):
        self.visited.append(url)

    def wait_for_load_state(self, *args, **kwargs):
        return None


class JobPastTagsV13Tests(unittest.TestCase):
    def test_relative_listing_age_is_parsed(self):
        examples = (
            ("Job Posting - Application Closed 5 months ago", 5.0),
            ("Application Closed 2 months ago", 2.0),
            ("Application Closed a month ago", 1.0),
            ("Application Closed 1 year ago", 12.0),
        )
        for text, expected in examples:
            with self.subTest(text=text):
                self.assertEqual(
                    job_tags.parse_relative_age_months(text), expected
                )

    def test_closed_single_listing_does_not_require_an_age(self):
        eligible, reason = job_tags.listing_eligibility(
            {"application_closed": True, "age_months": None},
            duplicate_context=False,
        )
        self.assertTrue(eligible)
        self.assertIn("single", reason)

    def test_duplicate_must_be_closed_and_at_least_two_months_old(self):
        cases = (
            ({"application_closed": False, "age_months": 5.0}, False),
            ({"application_closed": True, "age_months": None}, False),
            (
                {
                    "application_closed": True,
                    "age_months": 1.0,
                    "relative_age_text": "1 month ago",
                },
                False,
            ),
            (
                {
                    "application_closed": True,
                    "age_months": 2.0,
                    "relative_age_text": "2 months ago",
                },
                True,
            ),
            (
                {
                    "application_closed": True,
                    "age_months": 5.0,
                    "relative_age_text": "5 months ago",
                },
                True,
            ),
        )
        for record, expected in cases:
            with self.subTest(record=record):
                eligible, _ = job_tags.listing_eligibility(
                    record, duplicate_context=True
                )
                self.assertEqual(eligible, expected)

    def test_recent_duplicate_never_reaches_edit_processing(self):
        row = {
            "excel_row_number": 2,
            "company": "Example Company",
            "job_title": "Analyst",
            "student_groups": "BBA 2026",
            "tags_to_add_list": ["Past BBA Data"],
            "status_before": "Not Completed",
        }
        matches = [
            {
                "text": "Analyst",
                "href": "https://example.test/old",
                "match_type": "exact",
                "application_closed": True,
                "relative_age_text": "5 months ago",
                "age_months": 5.0,
            },
            {
                "text": "Analyst",
                "href": "https://example.test/recent",
                "match_type": "exact",
                "application_closed": True,
                "relative_age_text": "1 month ago",
                "age_months": 1.0,
            },
        ]
        load_info = {
            "load_more_clicks": 0,
            "load_more_warning": "",
            "load_more_available_after_found": False,
        }
        processed_detail = {
            "duplicate_number": 1,
            "total_duplicates": 2,
            "href": "https://example.test/old",
            "web_current_tags": "",
            "missing_tags": "Past BBA Data",
            "status": "dry run - would update this duplicate",
            "error": "",
        }

        with (
            patch.object(
                job_tags,
                "collect_matching_job_links",
                return_value=(matches, load_info),
            ),
            patch.object(
                job_tags,
                "process_duplicate_listing",
                return_value=processed_detail,
            ) as process_listing,
        ):
            result = job_tags.process_one_row_on_current_company(
                object(), row, live=False, max_load_more=2
            )

        process_listing.assert_called_once()
        self.assertEqual(
            process_listing.call_args.kwargs["href"],
            "https://example.test/old",
        )
        self.assertEqual(result["eligible_closed_listings"], 1)
        self.assertEqual(result["duplicates_skipped_too_recent"], 1)

    def test_job_detail_url_converts_to_confirmed_edit_route(self):
        detail = (
            "https://your-school.admin.12twenty.com/"
            "jobPostings#/jobPostings/1000001?p=false"
        )
        self.assertEqual(
            job_tags.job_detail_url_to_edit_url(detail),
            "https://your-school.admin.12twenty.com/"
            "jobPostings#/jobPostings/1000001/edit/",
        )

    def test_existing_edit_route_is_not_duplicated(self):
        edit = "/jobPostings#/jobPostings/123/edit/?p=false"
        self.assertEqual(
            job_tags.job_detail_url_to_edit_url(edit),
            "https://your-school.admin.12twenty.com/"
            "jobPostings#/jobPostings/123/edit/",
        )

    def test_open_job_edit_page_uses_direct_route_first(self):
        page = FakePage()
        form = object()

        with patch.object(job_tags, "get_active_job_edit_form", return_value=form):
            result = job_tags.open_job_edit_page(
                page, "/jobPostings#/jobPostings/123?p=false"
            )

        self.assertIs(result, form)
        self.assertEqual(
            page.visited,
            [
                "https://your-school.admin.12twenty.com/"
                "jobPostings#/jobPostings/123/edit/"
            ],
        )

    def test_open_job_edit_page_falls_back_after_two_direct_failures(self):
        page = FakePage()
        form = object()

        with (
            patch.object(
                job_tags,
                "get_active_job_edit_form",
                side_effect=[TimeoutError("first"), TimeoutError("second")],
            ),
            patch.object(job_tags, "click_edit", return_value=form) as click_edit,
            patch.object(job_tags, "maybe_wait"),
        ):
            result = job_tags.open_job_edit_page(
                page, "/jobPostings#/jobPostings/123?p=false"
            )

        self.assertIs(result, form)
        self.assertEqual(len(page.visited), 3)
        self.assertTrue(page.visited[0].endswith("/123/edit/"))
        self.assertTrue(page.visited[1].endswith("/123/edit/"))
        self.assertTrue(page.visited[2].endswith("/123?p=false"))
        click_edit.assert_called_once_with(page)

    def test_atomic_workbook_save_replaces_original(self):
        class FakeWorkbook:
            def save(self, path):
                Path(path).write_text("new workbook", encoding="utf-8")

        with tempfile.TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "postings.xlsx"
            workbook_path.write_text("old workbook", encoding="utf-8")

            job_tags.save_workbook_or_stop(FakeWorkbook(), workbook_path)

            self.assertEqual(
                workbook_path.read_text(encoding="utf-8"), "new workbook"
            )
            self.assertEqual(list(Path(temp_dir).glob(".*.tmp_save_*.xlsx")), [])

    def test_safe_stop_is_file_driven(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            stop_file = Path(temp_dir) / "stop.txt"
            self.assertFalse(job_tags.safe_stop_requested(stop_file))
            stop_file.write_text("stop", encoding="utf-8")
            self.assertTrue(job_tags.safe_stop_requested(stop_file))


if __name__ == "__main__":
    unittest.main()
