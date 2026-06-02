import contextlib
import importlib.util
import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from openpyxl import load_workbook


def load_module(module_filename: str, module_name: str):
    module_path = Path(__file__).resolve().parents[1] / module_filename
    spec = importlib.util.spec_from_file_location(module_name, module_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class StandalonePhase3EmailEnrichmentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mod = load_module("phase3_email_enrichment.py", "gmaps_phase3_standalone_test")

    def build_success_record(self, *, website: str) -> dict[str, str]:
        return {
            "Name": "Studio Example",
            "Category": "Psychologist",
            "Tags": "",
            "Address": "Via Roma 1, Milano",
            "Street Address": "Via Roma 1",
            "City": "Milano",
            "State/Province": "MI",
            "Country": "Italy",
            "Hours": "",
            "Phone 1": "+39 02 1234567",
            "Phone 2": "",
            "Website": website,
            "Rating": "4.9",
            "Reviews Count": "12",
            "Google Maps URL": "https://maps.google.com/?cid=example",
            "Matched Queries": "Psicologo Milano",
        }

    def write_workbook(self, path: Path, sheets: list[tuple[str, list[dict[str, str]]]]) -> None:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for sheet_name, rows in sheets:
                pd.DataFrame(rows).to_excel(writer, index=False, sheet_name=sheet_name)

    def read_sheet(self, workbook_path: Path, sheet_name: str) -> tuple[list[str | None], list[dict[str, object]]]:
        workbook = load_workbook(workbook_path)
        try:
            worksheet = workbook[sheet_name]
            headers = [cell.value for cell in worksheet[1]]
            records: list[dict[str, object]] = []
            for row in worksheet.iter_rows(min_row=2, values_only=True):
                if all(value is None for value in row):
                    continue
                records.append(dict(zip(headers, row)))
            return headers, records
        finally:
            workbook.close()

    def test_extract_emails_from_plain_text(self):
        emails = self.mod.extract_emails_from_html("<html><body>Reach us at hello@example.com</body></html>")

        self.assertEqual(emails, ["hello@example.com"])

    def test_extract_emails_from_mailto_links(self):
        emails = self.mod.extract_emails_from_html(
            '<html><body><a href="mailto:info@example.com?subject=Hi">Email us</a></body></html>'
        )

        self.assertEqual(emails, ["info@example.com"])

    def test_extract_emails_from_obfuscated_text(self):
        html = "<html><body>Support: info (at) example dot com and sales [at] example [dot] it</body></html>"

        emails = self.mod.extract_emails_from_html(html)

        self.assertEqual(emails, ["info@example.com", "sales@example.it"])

    def test_coerce_windows_path_for_current_platform_translates_drive_paths_for_wsl(self):
        with patch.object(self.mod.sys, "platform", "linux"):
            converted = self.mod.coerce_windows_path_for_current_platform(
                r"C:\Users\Example\Desktop\GMAPS-Scraper\results\input.xlsx"
            )

        self.assertEqual(
            converted,
            "/mnt/c/Users/Example/Desktop/GMAPS-Scraper/results/input.xlsx",
        )

    def test_rank_same_domain_candidate_pages_prioritizes_contact_links(self):
        html = """
        <html><body>
            <a href="/services">Services</a>
            <a href="https://example.com/contact">Contact</a>
            <a href="/about-us">About us</a>
            <a href="https://facebook.com/example">Facebook</a>
            <a href="tel:+39021234567">Call</a>
            <a href="/downloads/brochure.pdf">Brochure</a>
            <a href="https://external.example.org/contact">External</a>
        </body></html>
        """

        candidates = self.mod.rank_same_domain_candidate_pages("https://example.com/", html, max_pages=5)
        urls = [candidate.url for candidate in candidates]

        self.assertEqual(urls[:2], ["https://example.com/contact", "https://example.com/about-us"])
        self.assertIn("https://example.com/services", urls)
        self.assertTrue(all("facebook.com" not in url for url in urls))
        self.assertTrue(all(not url.endswith(".pdf") for url in urls))
        self.assertTrue(all(url.startswith("https://example.com") for url in urls))

    def test_crawl_website_for_emails_uses_homepage_email(self):
        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return (
                "https://example.com/",
                "<html><body>Email us at hello@example.com</body></html>",
            )

        result = self.mod.crawl_website_for_emails("example.com", fetch_page=fake_fetch)

        self.assertEqual(result.primary_email, "hello@example.com")
        self.assertEqual(result.all_emails, ("hello@example.com",))
        self.assertEqual(result.email_source_url, "https://example.com/")
        self.assertEqual(result.email_crawl_status, "ok")
        self.assertEqual(result.email_crawl_error, "")

    def test_crawl_website_for_emails_finds_contact_page_email(self):
        pages = {
            "https://example.com/": (
                "https://example.com/",
                '<html><body><a href="/contact">Contact</a></body></html>',
            ),
            "https://example.com/contact": (
                "https://example.com/contact",
                "<html><body>Write to contact@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        result = self.mod.crawl_website_for_emails("example.com", fetch_page=fake_fetch)

        self.assertEqual(result.primary_email, "contact@example.com")
        self.assertEqual(result.all_emails, ("contact@example.com",))
        self.assertEqual(result.email_source_url, "https://example.com/contact")
        self.assertEqual(result.email_crawl_status, "ok")

    def test_crawl_website_for_emails_ranks_multiple_emails_across_pages(self):
        pages = {
            "https://example.com/": (
                "https://example.com/",
                """
                <html><body>
                    info@example.com
                    <a href="/contact">Contact</a>
                    <a href="/about">About</a>
                </body></html>
                """,
            ),
            "https://example.com/contact": (
                "https://example.com/contact",
                "<html><body>support@example.com</body></html>",
            ),
            "https://example.com/about": (
                "https://example.com/about",
                "<html><body>dr.smith@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        result = self.mod.crawl_website_for_emails("example.com", fetch_page=fake_fetch)

        self.assertEqual(result.primary_email, "dr.smith@example.com")
        self.assertEqual(
            result.all_emails,
            ("dr.smith@example.com", "support@example.com", "info@example.com"),
        )
        self.assertEqual(result.email_source_url, "https://example.com/about")
        self.assertEqual(result.email_crawl_status, "ok")

    def test_crawl_website_for_emails_returns_blank_fields_on_fetch_failure(self):
        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del url, timeout
            raise TimeoutError("timed out")

        result = self.mod.crawl_website_for_emails("example.com", fetch_page=fake_fetch)

        self.assertEqual(result.primary_email, "")
        self.assertEqual(result.all_emails, ())
        self.assertEqual(result.email_source_url, "")
        self.assertEqual(result.email_crawl_status, "fetch_failed")
        self.assertIn("timed out", result.email_crawl_error)

    def test_enrich_workbook_uses_raw_data_sheet_and_writes_new_sibling_output(self):
        input_businesses = [
            {
                "Category": "Ignored",
                "Company Name": "Ignored Co",
                "Website": "ignored.example.com",
                "Email": "ignored@example.com",
                "Contact Page": "https://ignored.example.com/contact",
            }
        ]
        input_raw_data = [self.build_success_record(website="example.com")]
        pages = {
            "https://example.com/": (
                "https://example.com/",
                '<html><body><a href="/contact">Contact</a></body></html>',
            ),
            "https://example.com/contact": (
                "https://example.com/contact",
                "<html><body>contact@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        with tempfile.TemporaryDirectory() as tmpdir:
            input_path = Path(tmpdir) / "combined.xlsx"
            self.write_workbook(
                input_path,
                [
                    ("Businesses", input_businesses),
                    ("Raw Data", input_raw_data),
                ],
            )

            output_path = self.mod.enrich_workbook(input_path, max_workers=1, fetch_page=fake_fetch)

            self.assertEqual(output_path, input_path.with_name("combined_with_emails.xlsx"))
            self.assertNotEqual(output_path, input_path)
            self.assertTrue(output_path.exists())

            workbook = load_workbook(output_path)
            try:
                self.assertEqual(workbook.sheetnames, ["Businesses", "Raw Data"])
            finally:
                workbook.close()

            business_headers, business_rows = self.read_sheet(output_path, "Businesses")
            raw_headers, raw_rows = self.read_sheet(output_path, "Raw Data")
            business_values = business_rows[0]
            raw_values = raw_rows[0]

            self.assertEqual(business_headers, self.mod.DIRECTORY_COLUMN_ORDER)
            self.assertEqual(raw_headers, self.mod.EXPORT_COLUMN_ORDER + self.mod.PHASE3_RAW_EXTRA_COLUMNS)
            self.assertEqual(business_values["Email"], "contact@example.com")
            self.assertEqual(business_values["Contact Page"], "https://example.com/contact")
            self.assertEqual(raw_values["Primary Email"], "contact@example.com")
            self.assertEqual(raw_values["All Emails"], "contact@example.com")
            self.assertEqual(raw_values["Email Source URL"], "https://example.com/contact")
            self.assertEqual(raw_values["Email Crawl Status"], "ok")
            self.assertIsNone(raw_values["Email Crawl Error"])

    def test_enrich_workbook_uses_first_sheet_for_legacy_single_sheet_input(self):
        input_rows = [self.build_success_record(website="example.com")]
        pages = {
            "https://example.com/": (
                "https://example.com/",
                "<html><body>legacy@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        with tempfile.TemporaryDirectory() as tmpdir:
            input_path = Path(tmpdir) / "legacy.xlsx"
            self.write_workbook(input_path, [("Legacy", input_rows)])

            output_path = self.mod.enrich_workbook(input_path, max_workers=1, fetch_page=fake_fetch)

            workbook = load_workbook(output_path)
            try:
                self.assertEqual(workbook.sheetnames, ["Businesses", "Raw Data"])
            finally:
                workbook.close()

            _, business_rows = self.read_sheet(output_path, "Businesses")
            raw_headers, raw_rows = self.read_sheet(output_path, "Raw Data")

            self.assertEqual(raw_headers, self.mod.EXPORT_COLUMN_ORDER + self.mod.PHASE3_RAW_EXTRA_COLUMNS)
            self.assertEqual(business_rows[0]["Email"], "legacy@example.com")
            self.assertEqual(raw_rows[0]["Primary Email"], "legacy@example.com")
            self.assertEqual(raw_rows[0]["Email Crawl Status"], "ok")

    def test_enrich_workbook_replaces_existing_email_columns(self):
        input_row = self.build_success_record(website="example.com")
        input_row.update(
            {
                "Primary Email": "old@example.com",
                "All Emails": "old@example.com, backup@example.com",
                "Email Source URL": "https://example.com/old-contact",
                "Email Crawl Status": "old_status",
                "Email Crawl Error": "old error",
            }
        )
        pages = {
            "https://example.com/": (
                "https://example.com/",
                '<html><body><a href="/contact">Contact</a></body></html>',
            ),
            "https://example.com/contact": (
                "https://example.com/contact",
                "<html><body>fresh@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        with tempfile.TemporaryDirectory() as tmpdir:
            input_path = Path(tmpdir) / "already_enriched.xlsx"
            self.write_workbook(
                input_path,
                [
                    ("Businesses", [{"Company Name": "Ignored"}]),
                    ("Raw Data", [input_row]),
                ],
            )

            output_path = self.mod.enrich_workbook(input_path, max_workers=1, fetch_page=fake_fetch)
            _, raw_rows = self.read_sheet(output_path, "Raw Data")
            raw_values = raw_rows[0]

            self.assertEqual(raw_values["Primary Email"], "fresh@example.com")
            self.assertEqual(raw_values["All Emails"], "fresh@example.com")
            self.assertEqual(raw_values["Email Source URL"], "https://example.com/contact")
            self.assertEqual(raw_values["Email Crawl Status"], "ok")
            self.assertNotIn("old@example.com", [value for value in raw_values.values() if isinstance(value, str)])

    def test_enrich_workbook_does_not_modify_input_workbook(self):
        input_rows = [self.build_success_record(website="example.com")]
        pages = {
            "https://example.com/": (
                "https://example.com/",
                "<html><body>input-safe@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        with tempfile.TemporaryDirectory() as tmpdir:
            input_path = Path(tmpdir) / "source.xlsx"
            self.write_workbook(
                input_path,
                [
                    ("Businesses", [{"Company Name": "Ignored"}]),
                    ("Raw Data", input_rows),
                ],
            )
            original_bytes = input_path.read_bytes()

            output_path = self.mod.enrich_workbook(input_path, max_workers=1, fetch_page=fake_fetch)

            self.assertTrue(output_path.exists())
            self.assertEqual(input_path.read_bytes(), original_bytes)

    def test_main_prints_final_output_path(self):
        input_rows = [self.build_success_record(website="example.com")]
        pages = {
            "https://example.com/": (
                "https://example.com/",
                "<html><body>cli@example.com</body></html>",
            ),
        }

        def fake_fetch(url: str, timeout: int) -> tuple[str, str]:
            del timeout
            return pages[url]

        with tempfile.TemporaryDirectory() as tmpdir:
            input_path = Path(tmpdir) / "cli.xlsx"
            self.write_workbook(input_path, [("Raw Data", input_rows)])
            expected_output_path = input_path.with_name("cli_with_emails.xlsx")

            stdout = io.StringIO()
            with patch.object(self.mod, "fetch_html_page", side_effect=fake_fetch):
                with contextlib.redirect_stdout(stdout):
                    exit_code = self.mod.main([str(input_path), "--max-workers", "1"])

            output_lines = [line.strip() for line in stdout.getvalue().splitlines() if line.strip()]
            self.assertEqual(exit_code, 0)
            self.assertTrue(expected_output_path.exists())
            self.assertEqual(output_lines[-1], str(expected_output_path))

    def test_main_requires_input_workbook_cli_argument(self):
        stderr = io.StringIO()
        with contextlib.redirect_stderr(stderr):
            with self.assertRaises(SystemExit):
                self.mod.main(["--max-workers", "1"])


if __name__ == "__main__":
    unittest.main()
