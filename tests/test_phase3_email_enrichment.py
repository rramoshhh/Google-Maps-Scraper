import importlib.util
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


def load_main_module():
    module_path = Path(__file__).resolve().parents[1] / "main.py"
    spec = importlib.util.spec_from_file_location("gmaps_main_phase3_test", module_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class Phase3EmailEnrichmentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mod = load_main_module()

    def build_success_record(self, *, website: str) -> dict[str, str]:
        return {
            "_sequence": 1,
            "Status": "success",
            "Discovery Index": 1,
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

    def test_run_phase3_email_enrichment_writes_enriched_workbook(self):
        combined_records = [
            self.build_success_record(website="example.com"),
            {
                "_sequence": 2,
                "Status": "failed",
                "Discovery Index": 2,
                "Name": "Failed Record",
                "Website": "failed.example.com",
            },
        ]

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
            output_dir = Path(tmpdir)
            run_context = self.mod.RunContext(
                queries=("Psicologo Milano",),
                main_query="Psicologo Milano",
                started_at=datetime(2026, 4, 22, 10, 30, 0),
                output_dir=output_dir,
            )

            output_path = self.mod.run_phase3_email_enrichment(
                combined_records,
                run_context,
                max_workers=1,
                fetch_page=fake_fetch,
            )

            self.assertEqual(output_path.name, "psicologo_milano_2026-04-22_with_emails.xlsx")

            workbook = load_workbook(output_path)
            businesses_sheet = workbook["Businesses"]
            raw_sheet = workbook["Raw Data"]

            business_headers = [cell.value for cell in businesses_sheet[1]]
            business_row = [cell.value for cell in businesses_sheet[2]]
            business_values = dict(zip(business_headers, business_row))

            raw_headers = [cell.value for cell in raw_sheet[1]]
            raw_row = [cell.value for cell in raw_sheet[2]]
            raw_values = dict(zip(raw_headers, raw_row))

            self.assertEqual(
                raw_headers,
                self.mod.EXPORT_COLUMN_ORDER + self.mod.PHASE3_RAW_EXTRA_COLUMNS,
            )
            self.assertEqual(business_values["Email"], "contact@example.com")
            self.assertEqual(business_values["Contact Page"], "https://example.com/contact")
            self.assertEqual(raw_values["Primary Email"], "contact@example.com")
            self.assertEqual(raw_values["All Emails"], "contact@example.com")
            self.assertEqual(raw_values["Email Source URL"], "https://example.com/contact")
            self.assertEqual(raw_values["Email Crawl Status"], "ok")
            self.assertEqual(raw_values["Email Crawl Error"], None)


if __name__ == "__main__":
    unittest.main()
