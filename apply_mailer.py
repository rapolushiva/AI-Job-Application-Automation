"""Gemini AI Function Calling job-application email drafter and sender.

Reads matched LinkedIn hiring posts from linkedin_daily_matches.xlsx, uses Gemini API
function calling to evaluate skills & experience fit against your resume and draft a
tailored application email, attaches your PDF resume, and either saves drafts (.eml /
Excel summary / Gmail Drafts) or sends via Gmail SMTP.
"""

import argparse
from datetime import datetime
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
import imaplib
import json
import os
from pathlib import Path
import re
import shutil
import smtplib
import ssl
import time
from typing import Any, Dict, List, Optional, Tuple

from google import genai
from google.genai import types
import google.auth
from google.oauth2 import service_account
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from config import (
    DEFAULT_OUTPUT_XLSX,
    ResumeProfile,
    build_default_resume_profile,
    load_resume_from_pdf,
)


DEFAULT_SENDER_EMAIL = "your-email@gmail.com"
DEFAULT_APPLIED_LOG = str(Path(__file__).resolve().parent / "applied_jobs_log.json")
DEFAULT_DRAFTS_DIR = str(Path(__file__).resolve().parent / "email_drafts")
DEFAULT_DRAFTS_XLSX = str(Path(__file__).resolve().parent / "email_drafts_summary.xlsx")
DEFAULT_ENV_FILE = str(Path(__file__).resolve().parent / ".env")
DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"


def load_dotenv_if_present(env_path: str = DEFAULT_ENV_FILE) -> None:
    """Load key=value pairs from .env into os.environ without overwriting existing vars."""
    p = Path(env_path)
    if not p.exists():
        return
    for raw_line in p.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key = key.strip()
        val = val.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = val


# ---------------------------------------------------------------------------
# Gemini Function Declarations
# ---------------------------------------------------------------------------

PREPARE_EMAIL_TOOL = types.FunctionDeclaration(
    name="prepare_application_email",
    description=(
        "Call this tool when the job matches the candidate's AI/Python skills and ~3+ years "
        "experience. Generates a personalized, professional recruiter email referencing the "
        "candidate's relevant experience and attached resume."
    ),
    parameters_json_schema={
        "type": "object",
        "properties": {
            "to_email": {
                "type": "string",
                "description": "Primary recruiter email address from the job post.",
            },
            "recipient_name": {
                "type": "string",
                "description": "Recruiter's first name or full name (e.g. 'Sheeja', or 'Hiring Team' if unknown).",
            },
            "role_title": {
                "type": "string",
                "description": "Concise target job title extracted from the post.",
            },
            "subject": {
                "type": "string",
                "description": "Clear, professional email subject line including role and years of experience.",
            },
            "body": {
                "type": "string",
                "description": (
                    "Polite, concise, tailored application email body (120-200 words). "
                    "Highlight matching skills, relevant production experience from the candidate's resume, "
                    "current location/availability, and note that the resume PDF is attached."
                ),
            },
            "matched_skills": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Key skills from the candidate's resume that match this JD.",
            },
            "experience_fit_note": {
                "type": "string",
                "description": "1-2 sentence explanation of why the candidate's skills and experience fit this role.",
            },
        },
        "required": [
            "to_email",
            "recipient_name",
            "role_title",
            "subject",
            "body",
            "matched_skills",
            "experience_fit_note",
        ],
    },
)

SKIP_JOB_TOOL = types.FunctionDeclaration(
    name="skip_job",
    description=(
        "Call this tool when the job should NOT be emailed because of an experience mismatch "
        "(e.g., internship or asks for 7+ years), location/visa blocker (e.g., US-only/C2C/Australia onsite "
        "without India/remote eligibility), or unrelated tech stack."
    ),
    parameters_json_schema={
        "type": "object",
        "properties": {
            "reason": {
                "type": "string",
                "description": "Clear reason why this job was skipped.",
            },
            "experience_gap": {
                "type": "string",
                "description": "Experience or seniority mismatch note, if any.",
            },
            "missing_skills": {
                "type": "array",
                "items": {"type": "string"},
                "description": "Critical required skills missing from the candidate's resume.",
            },
        },
        "required": ["reason"],
    },
)


# ---------------------------------------------------------------------------
# Helpers: Excel loading, applied-log tracking, MIME building, SMTP / IMAP
# ---------------------------------------------------------------------------

def load_candidate_jobs(
    xlsx_path: str,
    allowed_fits: List[str],
    min_score: int = 55,
    sheet_name: str = "All Hiring Posts",
) -> List[Dict[str, Any]]:
    """Load jobs with recruiter email(s) matching fit/score criteria from the Excel workbook."""
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"Excel workbook not found: {xlsx_path}")

    wb = openpyxl.load_workbook(path, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found in {xlsx_path}. Available: {wb.sheetnames}")

    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h or "").strip() for h in rows[0]]
    col_idx = {name: i for i, name in enumerate(headers)}

    def get_val(row: Tuple, col_name: str) -> str:
        idx = col_idx.get(col_name)
        if idx is None or idx >= len(row) or row[idx] is None:
            return ""
        return str(row[idx]).strip()

    jobs: List[Dict[str, Any]] = []
    allowed_set = {f.lower() for f in allowed_fits}

    for row in rows[1:]:
        if not any(row):
            continue
        emails_raw = get_val(row, "Recruiter Email(s)")
        if not emails_raw:
            continue

        fit_cat = get_val(row, "Fit Category")
        score_str = get_val(row, "Match Score (%)")
        try:
            score = int(float(score_str)) if score_str else 0
        except ValueError:
            score = 0

        if allowed_set and fit_cat.lower() not in allowed_set:
            continue
        if score < min_score:
            continue

        emails = [e.strip() for e in emails_raw.split(",") if "@" in e]
        if not emails:
            continue

        jobs.append(
            {
                "scraped_date": get_val(row, "Scraped Date"),
                "fit_category": fit_cat,
                "match_score": score,
                "job_title": get_val(row, "Job Title"),
                "location": get_val(row, "Location"),
                "work_mode": get_val(row, "Work Mode"),
                "experience_required": get_val(row, "Experience Required"),
                "emails": emails,
                "primary_email": emails[0],
                "matched_skills": get_val(row, "Matched Resume Skills"),
                "fit_notes": get_val(row, "Fit Notes / Gaps"),
                "author": get_val(row, "Author"),
                "author_headline": get_val(row, "Author Headline"),
                "post_url": get_val(row, "Post URL"),
                "job_description": get_val(row, "Full Job Description"),
            }
        )

    return jobs


def load_applied_log(log_path: str) -> Dict[str, Any]:
    """Load history of already-emailed recruiters/posts to prevent duplicates."""
    p = Path(log_path)
    if not p.exists():
        return {"sent": {}}
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return {"sent": {}}


def save_applied_log(log_path: str, data: Dict[str, Any]) -> None:
    p = Path(log_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, indent=2), encoding="utf-8")


def make_job_dedup_key(job: Dict[str, Any]) -> str:
    email = job["primary_email"].lower()
    jd_prefix = re.sub(r"\s+", " ", job.get("job_description", "")[:100]).lower()
    return f"{email}::{jd_prefix}"


def create_gemini_client(
    credentials_path: Optional[str] = None,
    use_vertexai: bool = False,
    project: Optional[str] = None,
    location: str = "us-central1",
) -> genai.Client:
    """Create a Google GenAI client using Vertex AI credentials or Gemini API key.

    Priority:
      1. Explicit --credentials or GOOGLE_APPLICATION_CREDENTIALS -> Vertex AI SA JSON
      2. --vertexai or GOOGLE_GENAI_USE_VERTEXAI=true -> Vertex AI via ADC
      3. GEMINI_API_KEY / GOOGLE_API_KEY -> Gemini Developer API
      4. Fallback to local gcloud Application Default Credentials -> Vertex AI
    """
    scopes = ["https://www.googleapis.com/auth/cloud-platform"]
    sa_path = credentials_path or os.getenv("GOOGLE_APPLICATION_CREDENTIALS")

    if sa_path:
        path = Path(sa_path)
        if not path.exists():
            raise FileNotFoundError(f"Vertex AI credentials JSON not found: {sa_path}")
        sa_info = json.loads(path.read_text(encoding="utf-8"))
        creds = service_account.Credentials.from_service_account_file(str(path), scopes=scopes)
        proj = project or os.getenv("GOOGLE_CLOUD_PROJECT") or sa_info.get("project_id")
        if not proj:
            raise ValueError("Could not determine GCP project_id. Pass --project <project-id>.")
        loc = os.getenv("GOOGLE_CLOUD_LOCATION", location)
        print(f"[vertexai] Using Service Account '{path.name}' (project={proj}, location={loc})")
        return genai.Client(vertexai=True, project=proj, location=loc, credentials=creds)

    if use_vertexai or os.getenv("GOOGLE_GENAI_USE_VERTEXAI", "").lower() in ("1", "true", "yes"):
        creds, adc_proj = google.auth.default(scopes=scopes)
        proj = project or os.getenv("GOOGLE_CLOUD_PROJECT") or adc_proj
        if not proj:
            raise ValueError("Could not determine GCP project_id from ADC. Pass --project <project-id>.")
        loc = os.getenv("GOOGLE_CLOUD_LOCATION", location)
        print(f"[vertexai] Using Application Default Credentials (project={proj}, location={loc})")
        return genai.Client(vertexai=True, project=proj, location=loc, credentials=creds)

    api_key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if api_key:
        return genai.Client(api_key=api_key)

    try:
        creds, adc_proj = google.auth.default(scopes=scopes)
        proj = project or os.getenv("GOOGLE_CLOUD_PROJECT") or adc_proj
        if proj:
            loc = os.getenv("GOOGLE_CLOUD_LOCATION", location)
            print(f"[vertexai] Using Application Default Credentials (project={proj}, location={loc})")
            return genai.Client(vertexai=True, project=proj, location=loc, credentials=creds)
    except Exception:
        pass

    raise RuntimeError(
        "No valid Vertex AI credentials or GEMINI_API_KEY found.\n"
        "Pass Vertex AI credentials with:\n"
        "  python3 apply_mailer.py --credentials /path/to/service-account.json --resume /path/to/resume.pdf\n"
        "Or set GOOGLE_APPLICATION_CREDENTIALS=/path/to/service-account.json"
    )


def evaluate_and_draft_with_gemini(
    client: genai.Client,
    job: Dict[str, Any],
    profile: ResumeProfile,
    model_name: str = DEFAULT_GEMINI_MODEL,
) -> Dict[str, Any]:
    """Use Gemini API Function Calling to decide fit and draft a tailored email."""
    prompt = (
        "You are an intelligent career assistant helping a candidate apply to LinkedIn job posts.\n"
        "Carefully compare the CANDIDATE RESUME (skills, 3+ years experience, India/Hyderabad base) "
        "against the LINKEDIN JOB POST.\n\n"
        "Rules:\n"
        "1. Decide if the candidate is genuinely qualified and eligible based on skills, experience (~3+ years), "
        "and location/work-eligibility (skip internships, skip roles requiring 7+ years experience, and skip "
        "strictly US-only/C2C/abroad-onsite roles that do not allow India/remote).\n"
        "2. If eligible, call `prepare_application_email` using the recruiter email provided. "
        "Write a crisp, natural, non-generic email referencing specific matching skills from the JD and the "
        "candidate's real production projects from the resume (e.g., LLM orchestration, LangGraph, Vertex AI/OpenAI, "
        "RAG, OCR/Document AI, FastAPI/Flask/Django). Do NOT invent fake skills or experience. "
        "Always mention that the resume is attached.\n"
        "3. If not a good match or ineligible, call `skip_job` with a clear reason.\n\n"
        f"CANDIDATE RESUME:\n{profile.raw_text}\n\n"
        f"CANDIDATE CONTACT: {profile.name} | {os.getenv('SENDER_EMAIL', DEFAULT_SENDER_EMAIL)} | {profile.home_city}, {profile.home_country}\n\n"
        f"LINKEDIN JOB POST METADATA:\n"
        f"- Recruiter / Author: {job['author']} ({job['author_headline']})\n"
        f"- Recruiter Email: {job['primary_email']}\n"
        f"- Extracted Role: {job['job_title']}\n"
        f"- Location: {job['location']} | Work Mode: {job['work_mode']}\n"
        f"- Experience Mentioned: {job['experience_required']}\n"
        f"- Post URL: {job['post_url']}\n\n"
        f"FULL JOB DESCRIPTION:\n{job['job_description']}\n"
    )

    tool = types.Tool(function_declarations=[PREPARE_EMAIL_TOOL, SKIP_JOB_TOOL])
    config = types.GenerateContentConfig(
        tools=[tool],
        tool_config=types.ToolConfig(
            function_calling_config=types.FunctionCallingConfig(mode="ANY")
        ),
        temperature=0.25,
    )

    response = client.models.generate_content(
        model=model_name,
        contents=prompt,
        config=config,
    )

    function_calls = getattr(response, "function_calls", None) or []
    if not function_calls:
        return {
            "action": "skip",
            "reason": "Gemini did not return a function call.",
            "experience_gap": "",
            "missing_skills": [],
        }

    fc = function_calls[0]
    args = dict(fc.args or {})
    if fc.name == "prepare_application_email":
        return {
            "action": "email",
            "to_email": args.get("to_email") or job["primary_email"],
            "recipient_name": args.get("recipient_name") or job["author"] or "Hiring Team",
            "role_title": args.get("role_title") or job["job_title"],
            "subject": args.get("subject") or f"Application for {job['job_title']} - {profile.name}",
            "body": args.get("body") or "",
            "matched_skills": args.get("matched_skills") or [],
            "experience_fit_note": args.get("experience_fit_note") or "",
        }

    return {
        "action": "skip",
        "reason": args.get("reason", "Skipped by Gemini fit check."),
        "experience_gap": args.get("experience_gap", ""),
        "missing_skills": args.get("missing_skills", []),
    }


def build_email_message(
    sender_email: str,
    to_email: str,
    subject: str,
    body: str,
    resume_pdf_path: Optional[str] = None,
) -> EmailMessage:
    """Construct a MIME EmailMessage with optional PDF resume attachment."""
    msg = EmailMessage()
    msg["From"] = sender_email
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.set_content(body)

    if resume_pdf_path:
        pdf_path = Path(resume_pdf_path)
        if not pdf_path.exists():
            raise FileNotFoundError(f"Resume PDF not found for attachment: {resume_pdf_path}")
        pdf_bytes = pdf_path.read_bytes()
        msg.add_attachment(
            pdf_bytes,
            maintype="application",
            subtype="pdf",
            filename=pdf_path.name,
        )

    return msg


def save_eml_draft(msg: EmailMessage, drafts_dir: str, index: int, role_title: str) -> Path:
    """Save an .eml file (ready to open in Thunderbird/mail client) with attachment."""
    out_dir = Path(drafts_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    safe_role = re.sub(r"[^a-zA-Z0-9_-]+", "_", role_title).strip("_")[:40] or "role"
    date_tag = datetime.now().strftime("%Y%m%d")
    eml_path = out_dir / f"{date_tag}_{index:02d}_{safe_role}.eml"
    eml_path.write_bytes(msg.as_bytes())
    return eml_path


def save_gmail_draft(msg: EmailMessage, sender_email: str, app_password: str) -> None:
    """Append the MIME message directly to Gmail's Drafts folder via IMAP."""
    with imaplib.IMAP4_SSL("imap.gmail.com", 993) as imap:
        imap.login(sender_email, app_password)
        status, _ = imap.append(
            '"[Gmail]/Drafts"',
            "\\Draft",
            imaplib.Time2Internaldate(time.time()),
            msg.as_bytes(),
        )
        if status != "OK":
            raise RuntimeError(f"Failed to save Gmail draft (IMAP status: {status})")


def send_via_gmail_smtp(msg: EmailMessage, sender_email: str, app_password: str) -> None:
    """Send an EmailMessage via Gmail SMTP over SSL."""
    clean_password = app_password.replace(" ", "").strip()
    context = ssl.create_default_context()
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as smtp:
            smtp.login(sender_email, clean_password)
            smtp.send_message(msg)
    except (smtplib.SMTPAuthenticationError, smtplib.SMTPServerDisconnected) as exc:
        raise RuntimeError(
            f"Gmail SMTP login failed for '{sender_email}' (password length={len(clean_password)}).\n"
            "Google requires a 16-character App Password (regular Gmail passwords are rejected by Gmail SMTP).\n"
            "1. Enable 2-Step Verification on your Google Account if not already enabled.\n"
            "2. Generate a 16-character App Password at: https://myaccount.google.com/apppasswords\n"
            f"3. Put GMAIL_APP_PASSWORD=<16-char-app-password> in {DEFAULT_ENV_FILE}\n"
            f"Underlying error: {exc}"
        ) from exc


def send_existing_drafts(
    drafts_dir: str,
    sender_email: str,
    app_password: str,
    log_file: str,
    delay: float = 3.0,
) -> int:
    """Send all unsent .eml files in drafts_dir via Gmail SMTP and archive them to drafts_dir/sent."""
    draft_folder = Path(drafts_dir)
    if not draft_folder.exists():
        print(f"[send-drafts] Drafts folder does not exist: {drafts_dir}")
        return 0

    eml_files = sorted(draft_folder.glob("*.eml"))
    if not eml_files:
        print(f"[send-drafts] No unsent .eml drafts found in {drafts_dir}")
        return 0

    sent_dir = draft_folder / "sent"
    sent_dir.mkdir(parents=True, exist_ok=True)
    applied_log = load_applied_log(log_file)
    sent_map = applied_log.setdefault("sent", {})

    sent_count = 0
    for idx, eml_path in enumerate(eml_files, start=1):
        msg = BytesParser(policy=policy.default).parsebytes(eml_path.read_bytes())
        to_email = str(msg["To"] or "").strip()
        subject = str(msg["Subject"] or "").strip()
        if sender_email and msg["From"] != sender_email:
            del msg["From"]
            msg["From"] = sender_email

        print(f"[{idx}/{len(eml_files)}] Sending '{eml_path.name}' -> {to_email}")
        send_via_gmail_smtp(msg, sender_email=sender_email, app_password=app_password)
        shutil.move(str(eml_path), str(sent_dir / eml_path.name))
        sent_count += 1

        body_part = msg.get_body(preferencelist=("plain",))
        body_preview = re.sub(r"\s+", " ", (body_part.get_content() if body_part else "")[:100]).lower()
        sent_map[f"{to_email.lower()}::{body_preview}"] = {
            "to": to_email,
            "subject": subject,
            "eml_file": eml_path.name,
            "sent_at": datetime.now().isoformat(),
        }
        save_applied_log(log_file, applied_log)
        print(f"  -> SENT and archived to {sent_dir / eml_path.name}")
        if idx < len(eml_files):
            time.sleep(delay)

    return sent_count


def write_drafts_summary_excel(records: List[Dict[str, Any]], output_xlsx: str) -> Path:
    """Save a clean Excel summary of drafted/sent/skipped applications."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Application Drafts"

    headers = [
        "Status",
        "To Email",
        "Role Title",
        "Location",
        "Match Score (%)",
        "Subject",
        "Email Body",
        "Matched Skills",
        "Gemini Fit / Skip Note",
        "Resume Attached",
        "Draft File (.eml)",
        "Post URL",
    ]
    widths = [16, 28, 26, 22, 15, 38, 60, 30, 38, 18, 34, 34]

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    ws.append(headers)
    for idx, width in enumerate(widths, start=1):
        c = ws.cell(row=1, column=idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"

    for r_idx, rec in enumerate(records, start=2):
        row = [
            rec.get("status", ""),
            rec.get("to_email", ""),
            rec.get("role_title", ""),
            rec.get("location", ""),
            rec.get("match_score", ""),
            rec.get("subject", ""),
            rec.get("body", ""),
            ", ".join(rec.get("matched_skills", [])),
            rec.get("note", ""),
            rec.get("resume_attached", ""),
            rec.get("eml_path", ""),
            rec.get("post_url", ""),
        ]
        ws.append(row)
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[r_idx].height = 95

    out = Path(output_xlsx)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


# ---------------------------------------------------------------------------
# Main orchestration
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Evaluate matched LinkedIn jobs with Gemini Function Calling, draft tailored emails, attach resume PDF, and send/save drafts."
    )
    parser.add_argument(
        "--input",
        default=DEFAULT_OUTPUT_XLSX,
        help=f"Input matched jobs Excel workbook (default: {DEFAULT_OUTPUT_XLSX})",
    )
    parser.add_argument(
        "--resume",
        default=None,
        help="Path to your resume PDF (required for attaching PDF when sending or creating Gmail drafts)",
    )
    parser.add_argument(
        "--mode",
        choices=["draft", "gmail-draft", "interactive", "send", "send-drafts"],
        default="draft",
        help=(
            "'draft' = save .eml + Excel preview; "
            "'gmail-draft' = save directly to Gmail Drafts; "
            "'interactive' = review & confirm each email before sending; "
            "'send' = evaluate with Gemini and send all approved emails automatically; "
            "'send-drafts' = send already-saved .eml drafts from --drafts-dir"
        ),
    )
    parser.add_argument(
        "--fit",
        nargs="+",
        default=["Perfect Fit", "Strong Fit"],
        help="Fit categories to consider (default: 'Perfect Fit' 'Strong Fit')",
    )
    parser.add_argument(
        "--min-score",
        type=int,
        default=55,
        help="Minimum Match Score (%%) from Excel to evaluate (default: 55)",
    )
    parser.add_argument(
        "--max-emails",
        type=int,
        default=10,
        help="Maximum number of jobs to process in one run (default: 10)",
    )
    parser.add_argument(
        "--sender-email",
        default=os.getenv("SENDER_EMAIL", DEFAULT_SENDER_EMAIL),
        help=f"Sender Gmail address (default: {DEFAULT_SENDER_EMAIL})",
    )
    parser.add_argument(
        "--model",
        default=DEFAULT_GEMINI_MODEL,
        help=f"Gemini model for function calling (default: {DEFAULT_GEMINI_MODEL})",
    )
    parser.add_argument(
        "--credentials",
        default=None,
        help="Path to Vertex AI Service Account JSON file (or set GOOGLE_APPLICATION_CREDENTIALS)",
    )
    parser.add_argument(
        "--vertexai",
        action="store_true",
        help="Force Vertex AI using gcloud Application Default Credentials (ignores GEMINI_API_KEY)",
    )
    parser.add_argument(
        "--project",
        default=None,
        help="GCP project ID for Vertex AI (auto-detected from credentials JSON / ADC if omitted)",
    )
    parser.add_argument(
        "--location",
        default="us-central1",
        help="Vertex AI region (default: us-central1)",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=3.0,
        help="Seconds to wait between sending emails in 'send' mode (default: 3.0)",
    )
    parser.add_argument(
        "--drafts-dir",
        default=DEFAULT_DRAFTS_DIR,
        help=f"Folder for .eml drafts (default: {DEFAULT_DRAFTS_DIR})",
    )
    parser.add_argument(
        "--summary-xlsx",
        default=DEFAULT_DRAFTS_XLSX,
        help=f"Excel summary of drafts/sent status (default: {DEFAULT_DRAFTS_XLSX})",
    )
    parser.add_argument(
        "--log-file",
        default=DEFAULT_APPLIED_LOG,
        help=f"JSON log preventing duplicate applications (default: {DEFAULT_APPLIED_LOG})",
    )
    return parser.parse_args()


def main() -> None:
    load_dotenv_if_present()
    args = parse_args()
    # Re-resolve sender email if loaded from .env after parse_args defaults
    if args.sender_email == DEFAULT_SENDER_EMAIL and os.getenv("SENDER_EMAIL"):
        args.sender_email = os.getenv("SENDER_EMAIL", DEFAULT_SENDER_EMAIL)

    app_password = os.getenv("GMAIL_APP_PASSWORD", "")
    if args.mode in ("send", "send-drafts", "interactive", "gmail-draft") and not app_password:
        raise RuntimeError(
            "GMAIL_APP_PASSWORD is not set.\n"
            "Create a Google App Password (https://myaccount.google.com/apppasswords) and either run:\n"
            '  export GMAIL_APP_PASSWORD="your-16-char-app-password"\n'
            f"or save GMAIL_APP_PASSWORD=your-16-char-app-password in {DEFAULT_ENV_FILE}"
        )

    if args.mode == "send-drafts":
        total_sent = send_existing_drafts(
            drafts_dir=args.drafts_dir,
            sender_email=args.sender_email,
            app_password=app_password,
            log_file=args.log_file,
            delay=args.delay,
        )
        print(f"\n[done] Sent {total_sent} existing draft(s) from {args.drafts_dir}.")
        return

    # Load resume profile & validate PDF if sending / Gmail-drafting
    if args.resume:
        profile = load_resume_from_pdf(args.resume)
        resume_pdf = args.resume
        print(f"[resume] Loaded PDF: {resume_pdf}")
    else:
        profile = build_default_resume_profile()
        resume_pdf = None
        if args.mode in ("send", "interactive", "gmail-draft"):
            raise ValueError(
                "--resume /path/to/your_resume.pdf is required in send/interactive/gmail-draft mode so your PDF is attached."
            )
        print("[resume] Using built-in profile (pass --resume /path/to/resume.pdf to attach PDF in drafts).")

    jobs = load_candidate_jobs(
        xlsx_path=args.input,
        allowed_fits=args.fit,
        min_score=args.min_score,
    )
    applied_log = load_applied_log(args.log_file)
    sent_map = applied_log.setdefault("sent", {})

    pending_jobs = [j for j in jobs if make_job_dedup_key(j) not in sent_map][: args.max_emails]
    print(f"[jobs] Found {len(jobs)} eligible jobs with emails; processing {len(pending_jobs)} new job(s).")

    if not pending_jobs:
        print("Nothing new to process.")
        return

    client = create_gemini_client(
        credentials_path=args.credentials,
        use_vertexai=args.vertexai,
        project=args.project,
        location=args.location,
    )
    summary_records: List[Dict[str, Any]] = []
    drafted_count = 0
    sent_count = 0
    skipped_count = 0

    for idx, job in enumerate(pending_jobs, start=1):
        print(f"\n[{idx}/{len(pending_jobs)}] Evaluating '{job['job_title']}' -> {job['primary_email']} ({job['location']})")
        decision = evaluate_and_draft_with_gemini(
            client=client,
            job=job,
            profile=profile,
            model_name=args.model,
        )

        if decision["action"] == "skip":
            skipped_count += 1
            print(f"  -> SKIPPED by Gemini: {decision['reason']}")
            summary_records.append(
                {
                    "status": "Skipped",
                    "to_email": job["primary_email"],
                    "role_title": job["job_title"],
                    "location": job["location"],
                    "match_score": job["match_score"],
                    "subject": "",
                    "body": "",
                    "matched_skills": [],
                    "note": decision["reason"],
                    "resume_attached": "No",
                    "eml_path": "",
                    "post_url": job["post_url"],
                }
            )
            continue

        msg = build_email_message(
            sender_email=args.sender_email,
            to_email=decision["to_email"],
            subject=decision["subject"],
            body=decision["body"],
            resume_pdf_path=resume_pdf,
        )
        eml_path = save_eml_draft(msg, drafts_dir=args.drafts_dir, index=idx, role_title=decision["role_title"])
        status = "Drafted"

        if args.mode == "gmail-draft":
            save_gmail_draft(msg, sender_email=args.sender_email, app_password=app_password)
            status = "Gmail Draft Saved"
            drafted_count += 1
            print(f"  -> Saved to Gmail Drafts: {decision['subject']}")

        elif args.mode == "interactive":
            print("-" * 60)
            print(f"To      : {decision['to_email']}")
            print(f"Subject : {decision['subject']}")
            print(f"Attach  : {Path(resume_pdf).name}")
            print(f"Fit Note: {decision['experience_fit_note']}")
            print("-" * 60)
            print(decision["body"])
            print("-" * 60)
            choice = input("Send this email? [y] Send / [s] Skip / [q] Quit: ").strip().lower()
            if choice == "q":
                break
            if choice == "y":
                send_via_gmail_smtp(msg, sender_email=args.sender_email, app_password=app_password)
                status = "Sent"
                sent_count += 1
                sent_map[make_job_dedup_key(job)] = {
                    "to": decision["to_email"],
                    "subject": decision["subject"],
                    "role": decision["role_title"],
                    "sent_at": datetime.now().isoformat(),
                }
                save_applied_log(args.log_file, applied_log)
                print("  -> SENT!")
            else:
                status = "Skipped (User)"
                skipped_count += 1

        elif args.mode == "send":
            send_via_gmail_smtp(msg, sender_email=args.sender_email, app_password=app_password)
            sent_dir = Path(args.drafts_dir) / "sent"
            sent_dir.mkdir(parents=True, exist_ok=True)
            shutil.move(str(eml_path), str(sent_dir / eml_path.name))
            eml_path = sent_dir / eml_path.name
            status = "Sent"
            sent_count += 1
            sent_map[make_job_dedup_key(job)] = {
                "to": decision["to_email"],
                "subject": decision["subject"],
                "role": decision["role_title"],
                "sent_at": datetime.now().isoformat(),
            }
            save_applied_log(args.log_file, applied_log)
            print(f"  -> SENT to {decision['to_email']} | Subject: {decision['subject']}")
            time.sleep(args.delay)

        else:
            drafted_count += 1
            print(f"  -> DRAFTED (.eml): {eml_path.name} | Subject: {decision['subject']}")

        summary_records.append(
            {
                "status": status,
                "to_email": decision["to_email"],
                "role_title": decision["role_title"],
                "location": job["location"],
                "match_score": job["match_score"],
                "subject": decision["subject"],
                "body": decision["body"],
                "matched_skills": decision["matched_skills"],
                "note": decision["experience_fit_note"],
                "resume_attached": Path(resume_pdf).name if resume_pdf else "No (--resume not set)",
                "eml_path": str(eml_path),
                "post_url": job["post_url"],
            }
        )

    summary_path = write_drafts_summary_excel(summary_records, args.summary_xlsx)
    print("\n" + "=" * 68)
    print("EMAIL APPLICATION SUMMARY")
    print("=" * 68)
    print(f"Processed jobs : {len(pending_jobs)}")
    print(f"Drafted        : {drafted_count}")
    print(f"Sent           : {sent_count}")
    print(f"Skipped        : {skipped_count}")
    print(f"Drafts folder  : {args.drafts_dir}")
    print(f"Summary Excel  : {summary_path}")
    print("=" * 68)


if __name__ == "__main__":
    main()
