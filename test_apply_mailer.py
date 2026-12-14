"""Unit tests for Gemini function-calling email drafter and PDF attachment builder."""

from email import policy
from email.parser import BytesParser
from pathlib import Path
import json
import os
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import openpyxl

from apply_mailer import (
    build_email_message,
    create_gemini_client,
    evaluate_and_draft_with_gemini,
    load_applied_log,
    load_candidate_jobs,
    load_dotenv_if_present,
    make_job_dedup_key,
    save_applied_log,
    save_eml_draft,
    send_existing_drafts,
    send_via_gmail_smtp,
    write_drafts_summary_excel,
)
from config import build_default_resume_profile
from excel_writer import save_jobs_to_excel
from extractor_matcher import RawPost, analyze_post


class _FakeModels:
    def __init__(self, fc_name: str, fc_args: dict):
        self._fc_name = fc_name
        self._fc_args = fc_args

    def generate_content(self, model, contents, config):
        fc = SimpleNamespace(name=self._fc_name, args=self._fc_args)
        return SimpleNamespace(function_calls=[fc])


class _FakeGeminiClient:
    def __init__(self, fc_name: str, fc_args: dict):
        self.models = _FakeModels(fc_name, fc_args)


class TestApplyMailer(unittest.TestCase):
    def setUp(self):
        self.profile = build_default_resume_profile()

    def test_load_candidate_jobs_from_excel(self):
        raw1 = RawPost(
            author="Sheeja Menon",
            author_headline="Talent Acquisition at Persistent",
            posted_time="1h",
            post_url="https://www.linkedin.com/feed/update/urn:li:activity:555/",
            text=(
                "We are hiring Gen AI Engineer in Hyderabad!\n"
                "Must have: Python, LangGraph, Azure OpenAI, RAG, ChromaDB, FastAPI.\n"
                "Share CV at sheeja_menon@persistent.com"
            ),
            search_keyword="gen ai engineer hiring",
            scraped_date="2026-12-14",
        )
        raw2 = RawPost(
            author="No Email Recruiter",
            author_headline="HR",
            posted_time="2h",
            post_url="https://www.linkedin.com/feed/update/urn:li:activity:556/",
            text="Hiring Gen AI Engineer in Bangalore! Skills: Python, LangGraph, RAG, ChromaDB. DM me.",
            search_keyword="gen ai engineer hiring",
            scraped_date="2026-12-14",
        )
        res1 = analyze_post(raw1, self.profile)
        res2 = analyze_post(raw2, self.profile)

        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx = Path(tmpdir) / "matches.xlsx"
            save_jobs_to_excel(
                str(xlsx),
                [res1, res2],
                total_scanned_today=2,
                keywords=["gen ai engineer hiring"],
                period="daily",
            )
            jobs = load_candidate_jobs(str(xlsx), allowed_fits=["Perfect Fit", "Strong Fit"], min_score=55)
            self.assertEqual(len(jobs), 1)
            self.assertEqual(jobs[0]["primary_email"], "sheeja_menon@persistent.com")

    def test_gemini_function_calling_prepare_and_skip(self):
        sample_job = {
            "author": "Sheeja Menon",
            "author_headline": "TA Lead",
            "primary_email": "sheeja_menon@persistent.com",
            "job_title": "Gen AI Engineer",
            "location": "Hyderabad",
            "work_mode": "Hybrid",
            "experience_required": "2-4 years",
            "post_url": "https://www.linkedin.com/feed/update/urn:li:activity:555/",
            "job_description": "Hiring Gen AI Engineer with LangGraph, Azure OpenAI, Python.",
            "match_score": 88,
        }

        fake_client = _FakeGeminiClient(
            "prepare_application_email",
            {
                "to_email": "sheeja_menon@persistent.com",
                "recipient_name": "Sheeja",
                "role_title": "Gen AI Engineer",
                "subject": "Application for Gen AI Engineer (3+ Yrs Exp | LangGraph & Azure OpenAI) - Candidate",
                "body": "Hi Sheeja,\n\nI am applying for the Gen AI Engineer role...\n\nRegards,\nCandidate",
                "matched_skills": ["Python", "LangGraph", "Azure OpenAI"],
                "experience_fit_note": "3+ years production Gen AI & LangGraph experience aligns directly.",
            },
        )
        res = evaluate_and_draft_with_gemini(fake_client, sample_job, self.profile)
        self.assertEqual(res["action"], "email")
        self.assertEqual(res["to_email"], "sheeja_menon@persistent.com")
        self.assertIn("LangGraph", res["subject"])

        skip_client = _FakeGeminiClient(
            "skip_job",
            {"reason": "Requires 8+ years experience", "experience_gap": "8+ vs 3+ yrs", "missing_skills": []},
        )
        skip_res = evaluate_and_draft_with_gemini(skip_client, sample_job, self.profile)
        self.assertEqual(skip_res["action"], "skip")
        self.assertIn("8+ years", skip_res["reason"])

    def test_email_attachment_eml_and_summary_excel(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / "Candidate_Resume.pdf"
            pdf_path.write_bytes(b"%PDF-1.4\n%fake-pdf-content\n")

            msg = build_email_message(
                sender_email="candidate@example.com",
                to_email="hr@example.com",
                subject="Application for AI Engineer - Candidate",
                body="Hello, please find my resume attached.",
                resume_pdf_path=str(pdf_path),
            )
            eml_path = save_eml_draft(msg, drafts_dir=tmpdir, index=1, role_title="AI Engineer")
            self.assertTrue(eml_path.exists())

            parsed = BytesParser(policy=policy.default).parsebytes(eml_path.read_bytes())
            attachments = list(parsed.iter_attachments())
            self.assertEqual(len(attachments), 1)
            self.assertEqual(attachments[0].get_filename(), "Candidate_Resume.pdf")
            self.assertEqual(attachments[0].get_payload(decode=True), b"%PDF-1.4\n%fake-pdf-content\n")

            summary_xlsx = write_drafts_summary_excel(
                [
                    {
                        "status": "Drafted",
                        "to_email": "hr@example.com",
                        "role_title": "AI Engineer",
                        "location": "Hyderabad",
                        "match_score": 88,
                        "subject": "Application for AI Engineer",
                        "body": "Hello...",
                        "matched_skills": ["Python", "LangGraph"],
                        "note": "Strong fit",
                        "resume_attached": "Candidate_Resume.pdf",
                        "eml_path": str(eml_path),
                        "post_url": "https://www.linkedin.com/in/hr/",
                    }
                ],
                str(Path(tmpdir) / "summary.xlsx"),
            )
            wb = openpyxl.load_workbook(summary_xlsx)
            self.assertEqual(wb["Application Drafts"].cell(row=2, column=2).value, "hr@example.com")

            log_path = Path(tmpdir) / "log.json"
            log = load_applied_log(str(log_path))
            key = make_job_dedup_key({"primary_email": "hr@example.com", "job_description": "Hiring AI Engineer"})
            log["sent"][key] = {"to": "hr@example.com"}
            save_applied_log(str(log_path), log)
            self.assertIn(key, load_applied_log(str(log_path))["sent"])

    def test_vertexai_credentials_priority_over_invalid_api_key(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            sa_path = Path(tmpdir) / "vertex-sa.json"
            sa_path.write_text(
                json.dumps({"type": "service_account", "project_id": "my-vertex-proj"}),
                encoding="utf-8",
            )
            with patch.dict(os.environ, {"GEMINI_API_KEY": "bad-key"}, clear=False), patch(
                "apply_mailer.service_account.Credentials.from_service_account_file",
                return_value="fake-creds",
            ), patch("apply_mailer.genai.Client", return_value="fake-vertex-client") as mock_client:
                client = create_gemini_client(credentials_path=str(sa_path), location="us-central1")
                self.assertEqual(client, "fake-vertex-client")
                mock_client.assert_called_once_with(
                    vertexai=True,
                    project="my-vertex-proj",
                    location="us-central1",
                    credentials="fake-creds",
                )

    def test_dotenv_and_send_existing_drafts(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            env_file = Path(tmpdir) / ".env"
            env_file.write_text('TEST_AUTOLINKED_VAR="hello-world"\n', encoding="utf-8")
            os.environ.pop("TEST_AUTOLINKED_VAR", None)
            load_dotenv_if_present(str(env_file))
            self.assertEqual(os.environ.get("TEST_AUTOLINKED_VAR"), "hello-world")
            os.environ.pop("TEST_AUTOLINKED_VAR", None)

            pdf_path = Path(tmpdir) / "Candidate_Resume.pdf"
            pdf_path.write_bytes(b"%PDF-1.4\n%fake\n")
            msg = build_email_message(
                sender_email="candidate@example.com",
                to_email="recruiter@example.com",
                subject="Application for Gen AI Engineer",
                body="Please find my resume attached.",
                resume_pdf_path=str(pdf_path),
            )
            drafts_dir = Path(tmpdir) / "email_drafts"
            eml_path = save_eml_draft(msg, drafts_dir=str(drafts_dir), index=1, role_title="Gen AI Engineer")
            log_path = Path(tmpdir) / "applied_log.json"

            with patch("apply_mailer.send_via_gmail_smtp") as mock_smtp:
                count = send_existing_drafts(
                    drafts_dir=str(drafts_dir),
                    sender_email="candidate@example.com",
                    app_password="app-pass",
                    log_file=str(log_path),
                    delay=0.0,
                )
                self.assertEqual(count, 1)
                mock_smtp.assert_called_once()
                self.assertFalse(eml_path.exists())
                self.assertTrue((drafts_dir / "sent" / eml_path.name).exists())
                log_data = load_applied_log(str(log_path))
                self.assertEqual(len(log_data["sent"]), 1)

    def test_send_via_gmail_smtp_strips_spaces_and_formats_auth_error(self):
        import smtplib
        msg = build_email_message("a@gmail.com", "b@example.com", "Subj", "Body")
        with patch("apply_mailer.smtplib.SMTP_SSL") as mock_smtp_cls:
            mock_smtp = mock_smtp_cls.return_value.__enter__.return_value
            send_via_gmail_smtp(msg, "a@gmail.com", "abcd efgh ijkl mnop")
            mock_smtp.login.assert_called_once_with("a@gmail.com", "abcdefghijklmnop")

        with patch("apply_mailer.smtplib.SMTP_SSL") as mock_smtp_cls:
            mock_smtp = mock_smtp_cls.return_value.__enter__.return_value
            mock_smtp.login.side_effect = smtplib.SMTPServerDisconnected("Connection unexpectedly closed")
            with self.assertRaises(RuntimeError) as ctx:
                send_via_gmail_smtp(msg, "a@gmail.com", "shortpass")
            self.assertIn("16-character App Password", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
