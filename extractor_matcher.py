"""Job detail extraction and resume matching logic for LinkedIn posts."""

from dataclasses import dataclass, field
import json
import os
import re
from typing import List, Optional, Tuple
from urllib.parse import parse_qs, unquote, urlparse

from config import ResumeProfile


EMAIL_REGEX = re.compile(
    r"\b[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}\b"
)
URL_REGEX = re.compile(r"https?://[^\s<>\"')]+")
EXP_REGEX = re.compile(
    r"(?:experience|exp)?[:\s\-]*(\d{1,2})\s*(?:\+|to|\-|–)?\s*(\d{1,2})?\s*(?:\+)?\s*(?:years?|yrs?)\b",
    re.IGNORECASE,
)

SEEKER_NEGATIVE_PATTERNS = [
    r"\bi am looking for (?:a |new )?(?:job|role|opportunity|opportunities|position)\b",
    r"\bi'm looking for (?:a |new )?(?:job|role|opportunity|opportunities|position)\b",
    r"\bactively looking for\b",
    r"\bopen to work\b",
    r"#opentowork\b",
    r"\bseeking (?:a )?(?:full[\s\-]?time|new) (?:role|job|opportunity)\b",
    r"\bhere is my resume\b",
    r"\bplease refer me\b",
]

HIRING_POSITIVE_PATTERNS = [
    r"#hiring\b",
    r"\bwe are hiring\b",
    r"\bwe're hiring\b",
    r"\bhiring now\b",
    r"\bhiring for\b",
    r"\bis hiring\b",
    r"\burgently hiring\b",
    r"\bimmediate hiring\b",
    r"\blooking for (?:an? )?(?:experienced |skilled |talented |senior |junior )?(?:gen\s?ai|ai|ml|llm|python|data|software|backend|full[\s\-]?stack)",
    r"\bopen(?:ing|ings) for\b",
    r"\bshare (?:me )?(?:your )?(?:profiles?|cv|resume)\b",
    r"\bsend (?:your )?(?:resume|cv|profile)\b",
    r"\bdrop your (?:cv|resume|email)\b",
    r"\bapply (?:here|now|at|via|link)\b",
    r"\bjob description\b",
    r"\bmust[\s\-]have\b",
    r"\bnotice period\b",
]

US_VISA_RESTRICTION_PATTERNS = [
    r"#usc2c\b",
    r"#c2c\b",
    r"#c2chiring\b",
    r"#usitc2c\b",
    r"#usjobs\b",
    r"#usitjobs\b",
    r"\bc2c\b",
    r"\bw2 only\b",
    r"\bus citizen\b",
    r"\bgreen card\b",
    r"\busc\s*/\s*gc\b",
    r"\bgc\s*/\s*usc\b",
    r"\bno sponsorship\b",
]

KNOWN_LOCATIONS = [
    "Hyderabad",
    "Bangalore",
    "Bengaluru",
    "Mumbai",
    "Pune",
    "Chennai",
    "Delhi",
    "New Delhi",
    "Noida",
    "Gurgaon",
    "Gurugram",
    "Kolkata",
    "Ahmedabad",
    "Kochi",
    "Remote",
    "Pan India",
    "India",
    "Alpharetta",
    "Irving",
    "Austin",
    "Dallas",
    "New York",
    "San Francisco",
    "Seattle",
    "Chicago",
    "Boston",
    "Atlanta",
    "USA",
    "United States",
    "UK",
    "London",
    "Dubai",
    "Singapore",
    "Canada",
    "Toronto",
]

INDIA_LOCATIONS = {
    "hyderabad",
    "bangalore",
    "bengaluru",
    "mumbai",
    "pune",
    "chennai",
    "delhi",
    "new delhi",
    "noida",
    "gurgaon",
    "gurugram",
    "kolkata",
    "ahmedabad",
    "kochi",
    "pan india",
    "india",
}

US_OR_ABROAD_HINTS = [
    "alpharetta",
    "irving",
    "texas",
    "tx",
    "ga",
    "georgia",
    "california",
    "ca",
    "new york",
    "ny",
    "austin",
    "dallas",
    "seattle",
    "chicago",
    "boston",
    "atlanta",
    "usa",
    "united states",
    "uk",
    "london",
    "canada",
    "toronto",
    "dubai",
]


@dataclass
class RawPost:
    """Raw LinkedIn post captured by the scraper."""

    author: str
    author_headline: str
    posted_time: str
    post_url: str
    text: str
    search_keyword: str = ""
    scraped_date: str = ""


@dataclass
class JobMatchResult:
    """Structured job details and resume fit evaluation."""

    scraped_date: str
    search_keyword: str
    author: str
    author_headline: str
    posted_time: str
    post_url: str
    is_hiring: bool
    job_title: str
    location: str
    work_mode: str
    experience_required: str
    emails: List[str] = field(default_factory=list)
    apply_links: List[str] = field(default_factory=list)
    match_score: int = 0
    fit_category: str = "Low Fit"
    matched_skills: List[str] = field(default_factory=list)
    gaps_or_notes: str = ""
    job_description: str = ""


def is_hiring_post(text: str) -> bool:
    """Determine if a LinkedIn post is an actual job hiring post."""
    if not text or len(text.strip()) < 25:
        return False

    lower = text.lower()
    for pat in SEEKER_NEGATIVE_PATTERNS:
        if re.search(pat, lower):
            return False

    hits = sum(1 for pat in HIRING_POSITIVE_PATTERNS if re.search(pat, lower))
    has_email = bool(EMAIL_REGEX.search(text))
    if hits >= 1 and (has_email or "hiring" in lower or "role" in lower or "position" in lower or "location" in lower):
        return True
    return hits >= 2


def extract_emails(text: str) -> List[str]:
    """Extract unique email addresses from post text."""
    found = EMAIL_REGEX.findall(text)
    seen = set()
    unique: List[str] = []
    for email in found:
        clean = email.strip().rstrip(".,;:)")
        low = clean.lower()
        if low not in seen:
            seen.add(low)
            unique.append(clean)
    return unique


def extract_apply_links(text: str) -> List[str]:
    """Extract non-hashtag application or career links from post text."""
    urls = URL_REGEX.findall(text)
    links: List[str] = []
    seen = set()
    for url in urls:
        clean = url.rstrip(".,;:)")
        if "linkedin.com/safety/go/" in clean.lower():
            parsed = urlparse(clean)
            target = parse_qs(parsed.query).get("url", [])
            if target:
                clean = unquote(target[0])
        low = clean.lower()
        if "linkedin.com/feed/hashtag" in low or "linkedin.com/in/" in low or "origin=hash_tag_from_feed" in low:
            continue
        if low not in seen:
            seen.add(low)
            links.append(clean)
    return links


def extract_work_mode(text: str) -> str:
    """Detect Remote, Hybrid, or Onsite work mode."""
    lower = text.lower()
    modes = []
    if re.search(r"\bremote\b|\bwfh\b|\bwork from home\b", lower):
        modes.append("Remote")
    if re.search(r"\bhybrid\b", lower):
        modes.append("Hybrid")
    if re.search(r"\bonsite\b|\bon[\s\-]site\b|\bwork from office\b|\bwfo\b", lower):
        modes.append("Onsite")
    return " / ".join(modes) if modes else "Not specified"


def extract_location(text: str) -> str:
    """Extract job location from structured markers, pipe headers, or known cities."""
    # 1. Explicit line-start label e.g., "Location: Irving, Texas" or "📍 Hyderabad"
    label_match = re.search(
        r"(?:^|\n)\s*(?:📍\s*)?(?:work\s*location|job\s*location|base\s*location|location)\s*[:\-–]\s*([^\n|•]{2,55})",
        text,
        re.IGNORECASE,
    )
    if label_match:
        candidate = re.sub(r"\s+", " ", label_match.group(1)).strip(" .,-|")
        if candidate:
            return candidate

    pin_match = re.search(r"📍\s*([^\n|•]{2,55})", text)
    if pin_match:
        candidate = re.sub(r"\s+", " ", pin_match.group(1)).strip(" .,-|")
        if candidate:
            return candidate

    # 2. Pipe-delimited first few lines e.g. "we are #hiring | AI/ML Engineer | Alpharetta GA(Onsite)"
    first_lines = "\n".join(text.splitlines()[:5])
    if "|" in first_lines:
        segments = [seg.strip() for seg in first_lines.split("|")]
        for seg in segments:
            seg_lower = seg.lower()
            if any(loc.lower() in seg_lower for loc in KNOWN_LOCATIONS) or re.search(
                r"\b[A-Z][a-z]+,?\s+(?:GA|TX|CA|NY|WA|NJ|IL|NC|FL)\b", seg
            ):
                return seg[:60]

    # 3. Direct city/country keyword scan
    matched_locs = []
    for loc in KNOWN_LOCATIONS:
        if re.search(rf"\b{re.escape(loc)}\b", text, re.IGNORECASE):
            if loc not in matched_locs:
                matched_locs.append(loc)
    if matched_locs:
        return ", ".join(matched_locs[:3])

    return "Not specified"


def extract_job_title(text: str) -> str:
    """Extract likely job title/role from the post."""
    # 1. Explicit label
    label_match = re.search(
        r"(?:role|position|job\s*title|title|designation|hiring\s*for|looking\s*for)\s*[:\-–]\s*([^\n|•]{3,70})",
        text,
        re.IGNORECASE,
    )
    if label_match:
        title = label_match.group(1).strip(" .,-|")
        if len(title) >= 3:
            return title

    # 2. Pipe-separated header line
    for line in text.splitlines()[:5]:
        if "|" in line:
            for seg in line.split("|"):
                seg_clean = seg.strip()
                if re.search(
                    r"\b(?:engineer|developer|architect|scientist|lead|intern|specialist|analyst|manager)\b",
                    seg_clean,
                    re.IGNORECASE,
                ) and "hiring" not in seg_clean.lower():
                    return seg_clean[:70]

    # 3. Common role phrase match
    role_match = re.search(
        r"\b((?:senior|sr\.?|lead|junior|jr\.?|staff)?\s*(?:gen\s*ai|generative\s*ai|ai\s*/?\s*ml|ai|llm|machine\s*learning|python|agentic\s*ai|nlp|rag|mlops)\s*(?:engineer|developer|architect|scientist|specialist)s?)\b",
        text,
        re.IGNORECASE,
    )
    if role_match:
        return re.sub(r"\s+", " ", role_match.group(1)).strip().title()

    return "AI / Tech Role (see JD)"


def extract_experience_required(text: str) -> str:
    """Extract required years of experience if mentioned."""
    matches = EXP_REGEX.findall(text)
    for low_str, high_str in matches:
        low = int(low_str)
        if low > 25:
            continue
        if high_str:
            high = int(high_str)
            if high <= 25:
                return f"{low}-{high} years"
        return f"{low}+ years"
    return "Not specified"


def _parse_min_experience(exp_str: str) -> Optional[int]:
    m = re.search(r"(\d+)", exp_str)
    return int(m.group(1)) if m else None


def score_against_resume(
    text: str,
    location: str,
    work_mode: str,
    exp_required: str,
    profile: ResumeProfile,
) -> Tuple[int, str, List[str], str]:
    """Score a job post against the candidate's ResumeProfile.

    Returns (score_0_to_100, fit_category, matched_skills, gaps_or_notes).
    """
    lower_text = text.lower()
    lower_loc = location.lower()
    notes: List[str] = []

    # 1. Skill matching (max 70 points)
    total_possible_weight = sum(info["weight"] for info in profile.core_skills.values())
    matched_skills: List[str] = []
    matched_weight = 0

    for skill_name, info in profile.core_skills.items():
        aliases = info["aliases"]
        if any(re.search(rf"(?<![a-z0-9]){re.escape(alias)}(?![a-z0-9])", lower_text) for alias in aliases):
            matched_skills.append(skill_name)
            matched_weight += info["weight"]

    # Normalize skill score generously: matching >= 55% of total weights should yield full 70 skill pts
    skill_ratio = min(1.0, matched_weight / max(1.0, total_possible_weight * 0.50))
    skill_score = round(skill_ratio * 70)

    # 2. Location & work authorization check (max 20 points)
    has_us_c2c_blocker = any(re.search(pat, lower_text) for pat in US_VISA_RESTRICTION_PATTERNS)
    is_india_loc = any(city in lower_loc for city in INDIA_LOCATIONS)
    is_remote = "remote" in work_mode.lower() or "remote" in lower_loc
    is_abroad_loc = (
        any(re.search(rf"\b{re.escape(hint)}\b", lower_loc) for hint in US_OR_ABROAD_HINTS)
        and not is_india_loc
    )

    location_blocker = False
    if has_us_c2c_blocker or is_abroad_loc:
        if is_remote and not has_us_c2c_blocker:
            location_score = 10
            location_blocker = True
            notes.append(f"Remote role listed for '{location}' (verify India/work-auth eligibility)")
        else:
            location_score = 0
            location_blocker = True
            notes.append(f"Location/Visa mismatch ({location}; US/C2C or abroad onsite)")
    elif is_india_loc and profile.home_city.lower() in lower_loc:
        location_score = 20
        notes.append(f"Matches home city ({profile.home_city})")
    elif is_india_loc or (is_remote and not is_abroad_loc):
        location_score = 18
        if is_remote:
            notes.append("Remote-friendly")
        else:
            notes.append(f"India location ({location})")
    else:
        location_score = 10
        notes.append("Location not clearly specified")

    # 3. Experience alignment (max 10 points)
    min_exp = _parse_min_experience(exp_required)
    if min_exp is None:
        exp_score = 8
    elif min_exp <= profile.experience_years + 1:
        exp_score = 10
    elif min_exp <= profile.experience_years + 2:
        exp_score = 6
        notes.append(f"Asks {exp_required} (resume has {profile.experience_years:.0f}+ yrs)")
    else:
        exp_score = 0
        notes.append(f"Seniority gap: asks {exp_required} (resume has {profile.experience_years:.0f}+ yrs)")

    # Check if niche missing tech is explicitly required
    missing_common = []
    for tech in ["kubernetes", "aws sagemaker", "spark", "scala", "java", "c++", "rust", "react", "angular"]:
        if re.search(rf"\b{re.escape(tech)}\b", lower_text) and tech not in profile.raw_text.lower():
            missing_common.append(tech.title())
    if missing_common:
        notes.append("Also mentions: " + ", ".join(missing_common[:4]))

    total_score = max(0, min(100, skill_score + location_score + exp_score))

    # Check internship mismatch for experienced candidate
    is_intern_role = bool(re.search(r"\b(?:intern|internship)\b", lower_text[:300])) and profile.experience_years >= 2.0
    if is_intern_role:
        notes.append(f"Internship role (resume has {profile.experience_years:.0f}+ yrs exp)")

    # Determine Fit Category
    if location_blocker or is_intern_role:
        fit_category = "Partial Fit" if total_score >= 45 else "Low Fit"
    elif total_score >= 75 and len(matched_skills) >= 3:
        fit_category = "Perfect Fit"
    elif total_score >= 55 and len(matched_skills) >= 2:
        fit_category = "Strong Fit"
    elif total_score >= 35:
        fit_category = "Partial Fit"
    else:
        fit_category = "Low Fit"

    return total_score, fit_category, matched_skills, "; ".join(notes)


def _refine_with_llm(
    post_text: str,
    profile: ResumeProfile,
    provider: str,
) -> Optional[dict]:
    """Optionally use Gemini or OpenAI to extract structured fields and fit assessment."""
    prompt = (
        "You are an expert technical recruiter assistant. Analyze the LinkedIn job post below against the candidate's resume.\n"
        "Return ONLY valid JSON with keys:\n"
        '{"is_hiring": bool, "job_title": str, "location": str, "work_mode": str, '
        '"experience_required": str, "emails": [str], "match_score": int, '
        '"fit_category": "Perfect Fit"|"Strong Fit"|"Partial Fit"|"Low Fit", '
        '"matched_skills": [str], "gaps_or_notes": str}\n\n'
        f"CANDIDATE RESUME:\n{profile.raw_text}\n\n"
        f"LINKEDIN POST:\n{post_text}"
    )

    try:
        if provider == "gemini":
            api_key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
            if not api_key:
                return None
            from google import genai

            client = genai.Client(api_key=api_key)
            resp = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt,
                config={"response_mime_type": "application/json"},
            )
            return json.loads(resp.text)

        if provider == "openai":
            api_key = os.getenv("OPENAI_API_KEY")
            if not api_key:
                return None
            from openai import OpenAI

            client = OpenAI(api_key=api_key)
            resp = client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[{"role": "user", "content": prompt}],
                response_format={"type": "json_object"},
                temperature=0.1,
            )
            return json.loads(resp.choices[0].message.content)
    except Exception as exc:
        print(f"[warn] LLM refinement failed ({provider}): {exc}. Using local matcher.")
    return None


def analyze_post(
    raw: RawPost,
    profile: ResumeProfile,
    llm_provider: Optional[str] = None,
) -> JobMatchResult:
    """Parse a RawPost into a structured JobMatchResult and score it against the resume."""
    hiring = is_hiring_post(raw.text)
    emails = extract_emails(raw.text)
    links = extract_apply_links(raw.text)
    location = extract_location(raw.text)
    work_mode = extract_work_mode(raw.text)
    title = extract_job_title(raw.text)
    exp_req = extract_experience_required(raw.text)

    score, fit, matched_skills, notes = score_against_resume(
        text=raw.text,
        location=location,
        work_mode=work_mode,
        exp_required=exp_req,
        profile=profile,
    )

    if llm_provider and hiring:
        llm_data = _refine_with_llm(raw.text, profile, llm_provider)
        if isinstance(llm_data, dict):
            hiring = bool(llm_data.get("is_hiring", hiring))
            title = llm_data.get("job_title") or title
            location = llm_data.get("location") or location
            work_mode = llm_data.get("work_mode") or work_mode
            exp_req = llm_data.get("experience_required") or exp_req
            llm_emails = llm_data.get("emails") or []
            for em in llm_emails:
                if em and em not in emails:
                    emails.append(em)
            if isinstance(llm_data.get("match_score"), int):
                score = max(0, min(100, llm_data["match_score"]))
            if llm_data.get("fit_category") in {"Perfect Fit", "Strong Fit", "Partial Fit", "Low Fit"}:
                fit = llm_data["fit_category"]
            if isinstance(llm_data.get("matched_skills"), list) and llm_data["matched_skills"]:
                matched_skills = [str(s) for s in llm_data["matched_skills"]]
            if llm_data.get("gaps_or_notes"):
                notes = str(llm_data["gaps_or_notes"])

    return JobMatchResult(
        scraped_date=raw.scraped_date,
        search_keyword=raw.search_keyword,
        author=raw.author,
        author_headline=raw.author_headline,
        posted_time=raw.posted_time,
        post_url=raw.post_url,
        is_hiring=hiring,
        job_title=title,
        location=location,
        work_mode=work_mode,
        experience_required=exp_req,
        emails=emails,
        apply_links=links,
        match_score=score,
        fit_category=fit,
        matched_skills=matched_skills,
        gaps_or_notes=notes,
        job_description=raw.text.strip(),
    )
