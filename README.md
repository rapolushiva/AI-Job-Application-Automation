# AutoLinked — LinkedIn Hiring Post Scraper, Resume Matcher & Gemini Function-Calling Auto-Mailer

Automates finding daily hiring posts on LinkedIn, matching them against your PDF resume, exporting a styled Excel report (`.xlsx`), and drafting or sending personalized job application emails with your resume attached using **Google Gemini / Vertex AI Function Calling**.

---

## Architecture & Workflow

```
[1] main.py (Daily LinkedIn Scraper + Resume Matcher)
     ├─ Opens Chrome via Selenium (supports persistent session & SDUI/classic LinkedIn DOM)
     ├─ Expands "...more" buttons to read full job descriptions
     ├─ Filters out job-seeker posts (#opentowork) vs real hiring posts
     ├─ Extracts: Role, Location, Work Mode, Experience, Recruiter Email(s), Apply Links
     ├─ Scores against your PDF resume (local weighted matcher + optional Gemini/OpenAI)
     └─ Exports deduplicated daily results to linkedin_daily_matches.xlsx
          ├── Summary (counts & top locations)
          ├── Perfect & Strong Fits (top matches)
          └── All Hiring Posts (full history)

[2] apply_mailer.py (Gemini Function Calling + Email Drafter / Sender)
     ├─ Reads matched jobs with recruiter emails from linkedin_daily_matches.xlsx
     ├─ Calls Gemini / Vertex AI with Function Declarations:
     │     ├── prepare_application_email(...) -> tailored subject & body
     │     └── skip_job(...)                  -> skips mismatches (exp/location/stack)
     ├─ Attaches your resume PDF
     └─ Modes:
           ├── draft       -> saves .eml drafts + email_drafts_summary.xlsx
           ├── gmail-draft -> uploads drafts to Gmail Drafts via IMAP
           ├── interactive -> terminal review [y/s/q] before SMTP send
           ├── send        -> evaluates & sends approved emails via Gmail SMTP
           └── send-drafts -> sends already-saved .eml files from email_drafts/
```

---

## Project Structure

| File | Description |
| :--- | :--- |
| `main.py` | CLI entry point for scraping LinkedIn hiring posts and exporting `.xlsx`. |
| `scraper.py` | Selenium Chrome scraper handling LinkedIn SDUI & classic search cards. |
| `extractor_matcher.py` | Hiring-post classifier, email/location/title/experience extractor, and resume scorer. |
| `excel_writer.py` | Styled `openpyxl` workbook builder with daily deduplication and summary dashboard. |
| `config.py` | Default search keywords, date filters (`past-24h`, `past-week`), and PDF resume loader. |
| `apply_mailer.py` | Gemini / Vertex AI Function Calling evaluator, MIME PDF builder, `.eml`/Gmail draft & SMTP sender. |
| `.env.example` | Environment variable template (copy to `.env`; never commit `.env`). |
| `.gitignore` | Excludes secrets (`.env`, `*.json` keys), Chrome cookies, `.eml`, `.xlsx`, `.pdf`, and logs. |
| `test_pipeline.py` | Unit tests for scraping, matching, and Excel generation. |
| `test_apply_mailer.py` | Unit tests for Gemini function calling, `.eml` attachments, `.env`, and draft sending. |

---

## Prerequisites

- Python 3.10+
- Google Chrome installed (`/usr/bin/google-chrome`)
- Install Python dependencies:
  ```bash
  pip install -r requirements.txt
  ```

---

## Configuration (`.env`)

Copy `.env.example` to `.env` and fill in your credentials (**`.env` is gitignored**):

```bash
cp .env.example .env
```

Variables in `.env`:
- `CANDIDATE_NAME`, `CANDIDATE_TITLE`, `CANDIDATE_EXPERIENCE_YEARS`, `CANDIDATE_CITY`, `CANDIDATE_COUNTRY`
- `SENDER_EMAIL`: Your Gmail address.
- `GMAIL_APP_PASSWORD`: A **16-character Google App Password** (required by Gmail SMTP; regular account passwords will fail). Generate one at `https://myaccount.google.com/apppasswords` after enabling 2-Step Verification.
- **Vertex AI (Option A — recommended):**
  - `GOOGLE_APPLICATION_CREDENTIALS=/path/to/your-vertex-service-account.json`
  - `GOOGLE_CLOUD_PROJECT=your-gcp-project-id`
  - `GOOGLE_CLOUD_LOCATION=us-central1`
- **Gemini Developer API (Option B):**
  - `GEMINI_API_KEY=your-gemini-api-key`

---

## Usage

### Step 1: Scrape Daily LinkedIn Hiring Posts & Match Resume

1. **First run (log in to LinkedIn once in the opened Chrome window):**
   ```bash
   python3 main.py --period daily --resume /path/to/your_resume.pdf
   ```
   Sign in to LinkedIn in the Chrome window when prompted, then press `ENTER` in the terminal. Your session is saved in `chrome_linkedin_profile/`.

2. **Subsequent daily runs (headless):**
   ```bash
   python3 main.py --period daily --resume /path/to/your_resume.pdf --headless
   ```

3. **Custom keywords or weekly search:**
   ```bash
   python3 main.py --period weekly --max-posts 25 --keywords "gen ai engineer hiring" "rag engineer hiring"
   ```

4. **Optional LLM scoring during scraping:**
   ```bash
   python3 main.py --period daily --llm gemini
   ```

---

### Step 2: Draft or Send Tailored Emails via Gemini Function Calling

1. **Preview local `.eml` drafts + Excel summary (safe, does not send):**
   ```bash
   python3 apply_mailer.py --resume /path/to/your_resume.pdf --mode draft
   ```
   *(If using Vertex AI explicitly via `gcloud` ADC, add `--vertexai` or `--credentials /path/to/sa.json`.)*

2. **Send already-created `.eml` drafts in `email_drafts/`:**
   ```bash
   python3 apply_mailer.py --mode send-drafts
   ```

3. **Save drafts directly to your Gmail Drafts folder:**
   ```bash
   python3 apply_mailer.py --resume /path/to/your_resume.pdf --mode gmail-draft
   ```

4. **Interactive review in terminal before sending each email:**
   ```bash
   python3 apply_mailer.py --resume /path/to/your_resume.pdf --mode interactive
   ```

5. **Evaluate and send automatically in one step:**
   ```bash
   python3 apply_mailer.py --resume /path/to/your_resume.pdf --mode send
   ```
   Sent applications are tracked in `applied_jobs_log.json` so recruiters are never emailed twice for the same post.

---

## Running Tests

```bash
python3 -m unittest discover -v
```

---

## Security Notes Before Pushing to GitHub

Never commit:
- `.env` or any Google Cloud Service Account `.json` files
- `chrome_linkedin_profile/` (contains your active LinkedIn session cookies)
- `email_drafts/`, `*.eml`, `*.xlsx`, `applied_jobs_log.json`, or your personal `.pdf` resume

All of the above are already excluded in `.gitignore`.
