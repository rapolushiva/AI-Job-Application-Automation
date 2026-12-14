"""Styled Excel (.xlsx) generator with daily history deduplication and summary dashboard."""

from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from extractor_matcher import JobMatchResult


HEADERS = [
    "Scraped Date",
    "Fit Category",
    "Match Score (%)",
    "Job Title",
    "Location",
    "Work Mode",
    "Experience Required",
    "Recruiter Email(s)",
    "Apply Link(s)",
    "Matched Resume Skills",
    "Fit Notes / Gaps",
    "Author",
    "Author Headline",
    "Posted Time",
    "Search Keyword",
    "Post URL",
    "Full Job Description",
]

COLUMN_WIDTHS = {
    1: 13,   # Scraped Date
    2: 14,   # Fit Category
    3: 15,   # Match Score
    4: 28,   # Job Title
    5: 22,   # Location
    6: 14,   # Work Mode
    7: 18,   # Experience Required
    8: 28,   # Recruiter Email(s)
    9: 28,   # Apply Link(s)
    10: 34,  # Matched Resume Skills
    11: 36,  # Fit Notes / Gaps
    12: 20,  # Author
    13: 30,  # Author Headline
    14: 13,  # Posted Time
    15: 22,  # Search Keyword
    16: 36,  # Post URL
    17: 60,  # Full Job Description
}

FIT_STYLES: Dict[str, Dict[str, str]] = {
    "Perfect Fit": {"fill": "D1FAE5", "font": "065F46"},
    "Strong Fit": {"fill": "DBEAFE", "font": "1E40AF"},
    "Partial Fit": {"fill": "FEF3C7", "font": "92400E"},
    "Low Fit": {"fill": "F3F4F6", "font": "374151"},
}

FIT_PRIORITY = {
    "Perfect Fit": 4,
    "Strong Fit": 3,
    "Partial Fit": 2,
    "Low Fit": 1,
}

THIN_BORDER = Border(
    left=Side(style="thin", color="D1D5DB"),
    right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),
    bottom=Side(style="thin", color="D1D5DB"),
)


def _job_to_row(job: JobMatchResult) -> List:
    return [
        job.scraped_date,
        job.fit_category,
        job.match_score,
        job.job_title,
        job.location,
        job.work_mode,
        job.experience_required,
        ", ".join(job.emails) if job.emails else "",
        ", ".join(job.apply_links) if job.apply_links else "",
        ", ".join(job.matched_skills) if job.matched_skills else "",
        job.gaps_or_notes,
        job.author,
        job.author_headline,
        job.posted_time,
        job.search_keyword,
        job.post_url,
        job.job_description,
    ]


def _load_existing_rows(xlsx_path: Path) -> List[List]:
    """Load existing rows from 'All Hiring Posts' sheet if workbook exists."""
    if not xlsx_path.exists():
        return []
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        if "All Hiring Posts" not in wb.sheetnames:
            return []
        ws = wb["All Hiring Posts"]
        rows = []
        for idx, row in enumerate(ws.iter_rows(values_only=True)):
            if idx == 0:
                continue
            if any(cell is not None for cell in row):
                rows.append(list(row[: len(HEADERS)]))
        return rows
    except Exception:
        return []


def _dedup_and_merge(existing_rows: List[List], new_jobs: List[JobMatchResult]) -> List[List]:
    """Merge existing and new hiring posts, deduplicating by Post URL or JD prefix."""
    merged: Dict[str, List] = {}

    def make_key(row: List) -> str:
        url = str(row[15] or "").strip()
        jd = str(row[16] or "").strip()[:120].lower()
        if url and ("/feed/update/" in url or "/posts/" in url):
            return f"url:{url}"
        author = str(row[11] or "").strip().lower()
        return f"txt:{author}:{jd}"

    for row in existing_rows:
        while len(row) < len(HEADERS):
            row.append("")
        merged[make_key(row)] = row

    for job in new_jobs:
        row = _job_to_row(job)
        merged[make_key(row)] = row

    all_rows = list(merged.values())
    all_rows.sort(
        key=lambda r: (
            str(r[0] or ""),
            FIT_PRIORITY.get(str(r[1] or ""), 0),
            int(r[2] or 0),
        ),
        reverse=True,
    )
    return all_rows


def _populate_jobs_sheet(ws, rows: List[List]) -> None:
    """Write headers and styled data rows to a worksheet."""
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    ws.append(HEADERS)
    for col_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = COLUMN_WIDTHS.get(col_idx, 20)

    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    for row_idx, row_vals in enumerate(rows, start=2):
        ws.append(row_vals)
        fit_val = str(row_vals[1] or "Low Fit")
        fit_style = FIT_STYLES.get(fit_val, FIT_STYLES["Low Fit"])

        for col_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = THIN_BORDER
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)

            if col_idx in (1, 2, 3, 6, 14):
                cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)

            if col_idx == 2:
                cell.fill = PatternFill(
                    start_color=fit_style["fill"], end_color=fit_style["fill"], fill_type="solid"
                )
                cell.font = Font(name="Calibri", size=10, bold=True, color=fit_style["font"])
            elif col_idx == 3:
                cell.font = Font(name="Calibri", size=10, bold=True)
            elif col_idx == 16 and cell.value:
                url = str(cell.value)
                if url.startswith("http"):
                    cell.hyperlink = url
                    cell.font = Font(name="Calibri", size=10, color="2563EB", underline="single")

        ws.row_dimensions[row_idx].height = 68

    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{len(rows) + 1}"


def _populate_summary_sheet(
    ws,
    total_scanned_today: int,
    hiring_jobs_today: List[JobMatchResult],
    all_rows: List[List],
    keywords: List[str],
    period: str,
) -> None:
    """Create a readable Summary dashboard sheet."""
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 48

    title_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    section_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    ws["A1"] = "LinkedIn Daily Job Match Dashboard"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = title_fill
    ws["B1"].fill = title_fill
    ws.row_dimensions[1].height = 30

    today_fit_counts = Counter(j.fit_category for j in hiring_jobs_today)
    today_with_email = sum(1 for j in hiring_jobs_today if j.emails)
    all_fit_counts = Counter(str(r[1]) for r in all_rows)
    top_locations = Counter(
        str(r[4]) for r in all_rows if r[4] and str(r[4]) != "Not specified"
    ).most_common(8)

    metrics = [
        ("Run Timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Time Filter", period),
        ("Search Keywords", ", ".join(keywords)),
        ("", ""),
        ("--- TODAY'S RUN STATS ---", ""),
        ("Total Posts Scanned Today", total_scanned_today),
        ("Hiring Posts Found Today", len(hiring_jobs_today)),
        ("Perfect Fits Found Today", today_fit_counts.get("Perfect Fit", 0)),
        ("Strong Fits Found Today", today_fit_counts.get("Strong Fit", 0)),
        ("Partial Fits Found Today", today_fit_counts.get("Partial Fit", 0)),
        ("Low Fits Found Today", today_fit_counts.get("Low Fit", 0)),
        ("Posts with Recruiter Email Today", today_with_email),
        ("", ""),
        ("--- ALL-TIME STORED STATS ---", ""),
        ("Total Unique Hiring Posts Stored", len(all_rows)),
        ("Total Perfect Fits Stored", all_fit_counts.get("Perfect Fit", 0)),
        ("Total Strong Fits Stored", all_fit_counts.get("Strong Fit", 0)),
        ("", ""),
        ("--- TOP LOCATIONS FOUND ---", ""),
    ]
    for loc, cnt in top_locations:
        metrics.append((loc, cnt))

    for row_idx, (label, val) in enumerate(metrics, start=3):
        c1 = ws.cell(row=row_idx, column=1, value=label)
        c2 = ws.cell(row=row_idx, column=2, value=val)
        c1.alignment = Alignment(vertical="center", wrap_text=True)
        c2.alignment = Alignment(vertical="center", wrap_text=True)
        if str(label).startswith("---"):
            c1.font = Font(name="Calibri", size=11, bold=True, color="1E293B")
            c1.fill = section_fill
            c2.fill = section_fill
        elif label:
            c1.font = Font(name="Calibri", size=10, bold=True)
            c2.font = Font(name="Calibri", size=10)
            c1.border = THIN_BORDER
            c2.border = THIN_BORDER


def save_jobs_to_excel(
    output_path: str,
    new_results: List[JobMatchResult],
    total_scanned_today: int,
    keywords: List[str],
    period: str,
) -> Path:
    """Save matched hiring posts to a styled .xlsx workbook (preserving daily history)."""
    xlsx_path = Path(output_path)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)

    hiring_only = [r for r in new_results if r.is_hiring]
    existing_rows = _load_existing_rows(xlsx_path)
    all_rows = _dedup_and_merge(existing_rows, hiring_only)

    top_rows = [
        r for r in all_rows if str(r[1]) in ("Perfect Fit", "Strong Fit")
    ]
    top_rows.sort(
        key=lambda r: (FIT_PRIORITY.get(str(r[1]), 0), int(r[2] or 0), str(r[0] or "")),
        reverse=True,
    )

    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "Summary"
    _populate_summary_sheet(
        ws_summary,
        total_scanned_today=total_scanned_today,
        hiring_jobs_today=hiring_only,
        all_rows=all_rows,
        keywords=keywords,
        period=period,
    )

    ws_top = wb.create_sheet("Perfect & Strong Fits")
    _populate_jobs_sheet(ws_top, top_rows)

    ws_all = wb.create_sheet("All Hiring Posts")
    _populate_jobs_sheet(ws_all, all_rows)

    wb.save(xlsx_path)
    return xlsx_path
