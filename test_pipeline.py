"""Unit tests for LinkedIn post extraction, resume matching, HTML parsing, and Excel output."""

from pathlib import Path
import tempfile
import unittest

import openpyxl

from config import build_default_resume_profile
from excel_writer import save_jobs_to_excel
from extractor_matcher import RawPost, analyze_post
from scraper import _extract_post_from_card, build_search_url


class TestLinkedInJobPipeline(unittest.TestCase):
    def setUp(self):
        self.profile = build_default_resume_profile()

    def test_search_url_daily(self):
        url = build_search_url("gen ai engineer hiring", period="daily")
        self.assertIn("past-24h", url)
        self.assertIn("date_posted", url)
        self.assertIn("gen%20ai%20engineer%20hiring", url)

    def test_ideal_hyderabad_genai_match_is_perfect_fit(self):
        raw = RawPost(
            author="Recruiter One",
            author_headline="Tech Recruiter",
            posted_time="2h",
            post_url="https://www.linkedin.com/feed/update/urn:li:activity:111111/",
            text=(
                "We are #hiring a Gen AI Engineer in Hyderabad (Hybrid)!\n"
                "Experience: 2-4 years\n"
                "Must have: Python, LangGraph, Azure OpenAI, Gemini Vertex AI, RAG with ChromaDB, "
                "OCR / Document AI (Tesseract / PyMuPDF), and FastAPI.\n"
                "Share your resume at careers.ai@techcorp.in"
            ),
            search_keyword="gen ai engineer hiring",
            scraped_date="2026-12-14",
        )
        res = analyze_post(raw, self.profile)
        self.assertTrue(res.is_hiring)
        self.assertEqual(res.fit_category, "Perfect Fit")
        self.assertGreaterEqual(res.match_score, 75)
        self.assertEqual(res.emails, ["careers.ai@techcorp.in"])
        self.assertIn("Hyderabad", res.location)
        self.assertEqual(res.work_mode, "Hybrid")

    def test_us_c2c_post_from_screenshot_is_flagged(self):
        raw = RawPost(
            author="Abhishek Rana",
            author_headline="Team Lead | Talent Acquisition",
            posted_time="59m",
            post_url="https://www.linkedin.com/feed/update/urn:li:activity:222222/",
            text=(
                "we are #hiring | AI/ML Engineer | Alpharetta GA(Onsite)\n"
                "Must have-AI/ML, LLM, Python, NLP, Gen AI,\n"
                "share me profiles at abhishek.rana@eniacsys.com\n"
                "#aiml #c2chiring #usc2chiring #usitc2chiring #c2cjobs #usjobs"
            ),
            search_keyword="gen ai engineer hiring",
            scraped_date="2026-12-14",
        )
        res = analyze_post(raw, self.profile)
        self.assertTrue(res.is_hiring)
        self.assertEqual(res.emails, ["abhishek.rana@eniacsys.com"])
        self.assertIn("Alpharetta", res.location)
        self.assertNotEqual(res.fit_category, "Perfect Fit")
        self.assertIn("mismatch", res.gaps_or_notes.lower())

    def test_mumbai_python_genai_post_from_screenshot(self):
        raw = RawPost(
            author="Prakruthi G",
            author_headline="Talent Acquisition | RPO Partner for Wissen Technology",
            posted_time="3d",
            post_url="https://www.linkedin.com/feed/update/urn:li:activity:333333/",
            text=(
                "LinkedIn Hiring Post #wissen #wissentechnology\n"
                "Hiring Now | Python + Gen AI Engineers | Mumbai | Immediate to 15 Days Notice Preferred\n"
                "Skills: Python, Generative AI, LLM, RAG, LangChain, FastAPI.\n"
                "Send CV to prakruthi@wissen.com"
            ),
            search_keyword="gen ai engineer hiring",
            scraped_date="2026-12-14",
        )
        res = analyze_post(raw, self.profile)
        self.assertTrue(res.is_hiring)
        self.assertIn(res.fit_category, ("Perfect Fit", "Strong Fit"))
        self.assertEqual(res.emails, ["prakruthi@wissen.com"])
        self.assertIn("Mumbai", res.location)

    def test_job_seeker_post_is_filtered_out(self):
        raw = RawPost(
            author="Job Seeker",
            author_headline="AI Enthusiast",
            posted_time="4h",
            post_url="https://www.linkedin.com/feed/update/urn:li:activity:444444/",
            text="I am looking for a job as a Gen AI Engineer in Hyderabad. #opentowork Please refer me!",
            search_keyword="gen ai engineer hiring",
            scraped_date="2026-12-14",
        )
        res = analyze_post(raw, self.profile)
        self.assertFalse(res.is_hiring)

    def test_sdui_card_html_parsing(self):
        sdui_html = """
        <div data-view-name="feed-full-update">
          <a data-view-name="feed-actor" href="https://www.linkedin.com/in/abhijeet-y-b74150227/">
            <p>Abhijeet Y</p>
            <p>• 3rd+</p>
            <p>US IT Recruiter at iPeople Infosystems</p>
            <p>6m •</p>
          </a>
          <p data-view-name="feed-commentary">
            <span data-testid="expandable-text-box">NOW HIRING | GEN AI ENGINEER (PYTHON)<br/><br/>Location: Hyderabad (Remote)<br/>Skills: Python, LangGraph, Azure OpenAI, RAG, ChromaDB.<br/>Send resume to hr@example.com</span>
            <button data-testid="expandable-text-button">… more</button>
          </p>
        </div>
        """
        raw = _extract_post_from_card(sdui_html, keyword="gen ai engineer hiring", scraped_date="2026-12-14")
        self.assertIsNotNone(raw)
        self.assertEqual(raw.author, "Abhijeet Y")
        self.assertEqual(raw.author_headline, "US IT Recruiter at iPeople Infosystems")
        self.assertEqual(raw.posted_time, "6m")
        self.assertIn("Location: Hyderabad (Remote)", raw.text)
        res = analyze_post(raw, self.profile)
        self.assertEqual(res.fit_category, "Perfect Fit")
        self.assertEqual(res.emails, ["hr@example.com"])

    def test_sdui_listitem_without_data_view_name(self):
        spa_html = """
        <div role="listitem" componentkey="update-card-focusABC123FeedType_FLAGSHIP_SEARCH">
          <a href="https://www.linkedin.com/in/recruiter-xyz/">
            <p>Priya Nair</p>
            <p>• 2nd</p>
            <p>Talent Acquisition Lead at AI Labs</p>
            <p>2h •</p>
          </a>
          <p>
            <span data-testid="expandable-text-box">Hiring Gen AI Engineer in Bengaluru (Hybrid)<br/>Must have: Python, LangGraph, Gemini Vertex AI, RAG, ChromaDB.<br/>Send CV to priya@ailabs.in</span>
          </p>
        </div>
        """
        raw = _extract_post_from_card(spa_html, keyword="gen ai engineer hiring", scraped_date="2026-12-14")
        self.assertIsNotNone(raw)
        self.assertEqual(raw.author, "Priya Nair")
        self.assertEqual(raw.author_headline, "Talent Acquisition Lead at AI Labs")
        self.assertEqual(raw.posted_time, "2h")
        self.assertEqual(raw.post_url, "https://www.linkedin.com/in/recruiter-xyz/")
        res = analyze_post(raw, self.profile)
        self.assertEqual(res.fit_category, "Perfect Fit")
        self.assertEqual(res.emails, ["priya@ailabs.in"])

    def test_card_html_parsing_and_excel_export_dedup(self):
        sample_html = """
        <div class="feed-shared-update-v2" data-urn="urn:li:activity:999888">
          <span class="update-components-actor__name"><span aria-hidden="true">Neha Sharma</span></span>
          <span class="update-components-actor__description"><span aria-hidden="true">AI Recruiter</span></span>
          <span class="update-components-actor__sub-description"><span aria-hidden="true">1h •</span></span>
          <div class="update-components-text">
            We are hiring Gen AI Engineer in Bangalore (Remote).
            Skills: Python, LangGraph, Azure OpenAI, RAG, ChromaDB, FastAPI.
            Email: neha.hr@example.com
          </div>
        </div>
        """
        raw = _extract_post_from_card(sample_html, keyword="gen ai engineer hiring", scraped_date="2026-12-14")
        self.assertIsNotNone(raw)
        self.assertEqual(raw.author, "Neha Sharma")
        self.assertEqual(raw.posted_time, "1h")
        self.assertEqual(raw.post_url, "https://www.linkedin.com/feed/update/urn:li:activity:999888/")

        res = analyze_post(raw, self.profile)
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / "jobs.xlsx"
            save_jobs_to_excel(str(out_path), [res], total_scanned_today=1, keywords=["gen ai engineer hiring"], period="daily")
            # Run a second time with same post to verify deduplication
            save_jobs_to_excel(str(out_path), [res], total_scanned_today=1, keywords=["gen ai engineer hiring"], period="daily")

            wb = openpyxl.load_workbook(out_path)
            self.assertEqual(wb.sheetnames, ["Summary", "Perfect & Strong Fits", "All Hiring Posts"])
            ws_all = wb["All Hiring Posts"]
            # Header + 1 unique row (not 2)
            self.assertEqual(ws_all.max_row, 2)
            self.assertEqual(ws_all.cell(row=2, column=8).value, "neha.hr@example.com")


if __name__ == "__main__":
    unittest.main()
