"""CLI entry point for daily LinkedIn hiring post extraction and resume matching."""

import argparse
from typing import List, Optional

from config import (
    DEFAULT_CHROME_PROFILE_DIR,
    DEFAULT_KEYWORDS,
    DEFAULT_OUTPUT_XLSX,
    build_default_resume_profile,
    load_resume_from_pdf,
)
from excel_writer import save_jobs_to_excel
from extractor_matcher import JobMatchResult, analyze_post
from scraper import scrape_linkedin_posts


def print_console_summary(
    total_scanned: int,
    results: List[JobMatchResult],
    output_file: str,
) -> None:
    """Print an easy-to-read summary of today's matched hiring posts."""
    hiring = [r for r in results if r.is_hiring]
    perfect = [r for r in hiring if r.fit_category == "Perfect Fit"]
    strong = [r for r in hiring if r.fit_category == "Strong Fit"]
    with_email = [r for r in hiring if r.emails]

    print("\n" + "=" * 68)
    print("DAILY LINKEDIN JOB MATCH SUMMARY")
    print("=" * 68)
    print(f"Total posts scanned       : {total_scanned}")
    print(f"Hiring posts found        : {len(hiring)}")
    print(f"Perfect Fits              : {len(perfect)}")
    print(f"Strong Fits               : {len(strong)}")
    print(f"Posts with email details  : {len(with_email)}")
    print(f"Saved Excel workbook      : {output_file}")
    print("=" * 68)

    top_matches = sorted(
        [r for r in hiring if r.fit_category in ("Perfect Fit", "Strong Fit")],
        key=lambda x: x.match_score,
        reverse=True,
    )
    if top_matches:
        print("\nTOP MATCHES FOR YOUR RESUME:")
        for idx, job in enumerate(top_matches[:10], start=1):
            emails = ", ".join(job.emails) if job.emails else "No email in post"
            print(
                f"{idx}. [{job.fit_category} - {job.match_score}%] {job.job_title}\n"
                f"   Location : {job.location} ({job.work_mode})\n"
                f"   Email(s) : {emails}\n"
                f"   Skills   : {', '.join(job.matched_skills)}\n"
                f"   Post URL : {job.post_url or 'N/A'}"
            )
    else:
        print("\nNo Perfect/Strong fits found in this run. Check 'All Hiring Posts' in the Excel sheet.")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape daily LinkedIn hiring posts, match against your resume, and export to .xlsx"
    )
    parser.add_argument(
        "--keywords",
        nargs="+",
        default=DEFAULT_KEYWORDS,
        help="Search keywords for LinkedIn content search",
    )
    parser.add_argument(
        "--period",
        choices=["daily", "weekly", "monthly"],
        default="daily",
        help="LinkedIn date filter ('daily' = past 24 hours, default: daily)",
    )
    parser.add_argument(
        "--max-posts",
        type=int,
        default=25,
        help="Max posts to collect per keyword (default: 25)",
    )
    parser.add_argument(
        "--resume",
        type=str,
        default=None,
        help="Optional path to your resume PDF (defaults to built-in configurable profile)",
    )
    parser.add_argument(
        "--output",
        type=str,
        default=DEFAULT_OUTPUT_XLSX,
        help=f"Output Excel file path (default: {DEFAULT_OUTPUT_XLSX})",
    )
    parser.add_argument(
        "--profile-dir",
        type=str,
        default=DEFAULT_CHROME_PROFILE_DIR,
        help="Chrome user-data-dir to persist your LinkedIn login session",
    )
    parser.add_argument(
        "--debug-port",
        type=int,
        default=None,
        help="Attach to an already-open Chrome started with --remote-debugging-port=9222",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome headless (only use after logging in once interactively)",
    )
    parser.add_argument(
        "--llm",
        choices=["gemini", "openai"],
        default=None,
        help="Optional LLM scoring using GEMINI_API_KEY or OPENAI_API_KEY",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    if args.resume:
        print(f"[resume] Loading PDF resume: {args.resume}")
        profile = load_resume_from_pdf(args.resume)
    else:
        profile = build_default_resume_profile()
        print(f"[resume] Using built-in profile for {profile.name} ({profile.title}, {profile.home_city})")

    raw_posts = scrape_linkedin_posts(
        keywords=args.keywords,
        period=args.period,
        max_posts_per_keyword=args.max_posts,
        profile_dir=args.profile_dir,
        headless=args.headless,
        debug_port=args.debug_port,
    )

    results: List[JobMatchResult] = [
        analyze_post(post, profile=profile, llm_provider=args.llm)
        for post in raw_posts
    ]

    saved_path = save_jobs_to_excel(
        output_path=args.output,
        new_results=results,
        total_scanned_today=len(raw_posts),
        keywords=args.keywords,
        period=args.period,
    )

    print_console_summary(
        total_scanned=len(raw_posts),
        results=results,
        output_file=str(saved_path),
    )


if __name__ == "__main__":
    main()
