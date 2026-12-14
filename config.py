"""Configuration, search defaults, and resume profile loader."""

from dataclasses import dataclass, field
import os
from pathlib import Path
from typing import Dict, List
import fitz  # PyMuPDF


DEFAULT_KEYWORDS: List[str] = [
    "gen ai engineer hiring",
    "ai engineer hiring",
    "llm engineer hiring",
    "python gen ai hiring",
    "langgraph hiring",
]

# LinkedIn datePosted filter values
DATE_FILTERS: Dict[str, str] = {
    "daily": "past-24h",
    "weekly": "past-week",
    "monthly": "past-month",
}

DEFAULT_CHROME_PROFILE_DIR = str(Path(__file__).resolve().parent / "chrome_linkedin_profile")
DEFAULT_OUTPUT_XLSX = str(Path(__file__).resolve().parent / "linkedin_daily_matches.xlsx")


@dataclass
class ResumeProfile:
    """Structured representation of the candidate's resume for job matching."""

    name: str
    title: str
    experience_years: float
    home_country: str
    home_city: str
    preferred_locations: List[str]
    open_to_relocate_india: bool = True
    requires_visa_sponsorship_outside_home: bool = True
    core_skills: Dict[str, Dict] = field(default_factory=dict)
    raw_text: str = ""


def build_default_resume_profile() -> ResumeProfile:
    """Default configurable profile; pass --resume /path/to/resume.pdf for your actual resume."""
    name = os.getenv("CANDIDATE_NAME", "Candidate Name")
    title = os.getenv("CANDIDATE_TITLE", "AI Engineer")
    try:
        exp_years = float(os.getenv("CANDIDATE_EXPERIENCE_YEARS", "3.0"))
    except ValueError:
        exp_years = 3.0
    home_city = os.getenv("CANDIDATE_CITY", "Hyderabad")
    home_country = os.getenv("CANDIDATE_COUNTRY", "India")

    core_skills = {
        "Python": {"aliases": ["python", "oop"], "weight": 10},
        "Generative AI": {"aliases": ["gen ai", "genai", "generative ai", "llm", "llms", "large language model"], "weight": 14},
        "LangGraph / Agentic AI": {"aliases": ["langgraph", "agentic ai", "multi-agent", "ai agent", "agents", "function calling"], "weight": 14},
        "Azure OpenAI / GPT": {"aliases": ["azure openai", "openai", "gpt", "gpt-4", "gpt4"], "weight": 10},
        "Gemini / Vertex AI": {"aliases": ["gemini", "vertex ai", "google gemini"], "weight": 10},
        "RAG / Vector DB": {"aliases": ["rag", "retrieval-augmented", "retrieval augmented", "chromadb", "chroma", "vector db", "vectordb", "langchain"], "weight": 12},
        "Prompt Engineering": {"aliases": ["prompt engineering", "prompt"], "weight": 5},
        "OCR / Document AI": {"aliases": ["ocr", "tesseract", "pymupdf", "pypdf", "pypdf2", "document ai", "aws extractor", "textract"], "weight": 9},
        "FastAPI / Flask / Django": {"aliases": ["fastapi", "flask", "django", "rest api", "api"], "weight": 7},
        "Deep Learning (PyTorch/TensorFlow)": {"aliases": ["pytorch", "tensorflow", "deep learning", "cnn"], "weight": 7},
        "Computer Vision (OpenCV/YOLO)": {"aliases": ["opencv", "yolo", "computer vision"], "weight": 5},
        "SQL / MySQL": {"aliases": ["mysql", "sql"], "weight": 4},
        "Web Scraping": {"aliases": ["web scraping", "scraping", "selenium", "beautifulsoup"], "weight": 3},
        "Deployment / Production": {"aliases": ["deployment", "production", "devops", "linux", "server"], "weight": 4},
    }

    raw_text = (
        f"{name} | {title} | {exp_years:.0f}+ years experience ({home_city}, {home_country}). "
        "Building production-grade Python automation and Generative AI pipelines. Expertise in LLM function calling, "
        "Agentic AI orchestration (LangGraph), OCR-based document intelligence (Tesseract, PyMuPDF, PyPDF2), "
        "and multi-model AI systems spanning Azure OpenAI and Google Gemini Vertex AI. RAG with ChromaDB and LangChain. "
        "Web frameworks: Flask, FastAPI, Django. Databases: MySQL, SQL. Deep Learning: CNN, PyTorch, TensorFlow, YOLO, OpenCV."
    )

    return ResumeProfile(
        name=name,
        title=title,
        experience_years=exp_years,
        home_country=home_country,
        home_city=home_city,
        preferred_locations=[
            home_city.lower(),
            "remote",
            "work from home",
            "wfh",
            "bangalore",
            "bengaluru",
            "mumbai",
            "pune",
            "chennai",
            "delhi",
            "ncr",
            "gurgaon",
            "gurugram",
            "noida",
            "india",
            "pan india",
        ],
        core_skills=core_skills,
        raw_text=raw_text,
    )


def load_resume_from_pdf(pdf_path: str) -> ResumeProfile:
    """Extract text from a PDF resume and combine it with the default matcher structure."""
    profile = build_default_resume_profile()
    path = Path(pdf_path)
    if not path.exists():
        raise FileNotFoundError(f"Resume PDF not found: {pdf_path}")

    doc = fitz.open(str(path))
    pages_text = [page.get_text("text") for page in doc]
    doc.close()
    extracted = "\n".join(pages_text).strip()
    if extracted:
        profile.raw_text = extracted
    return profile
