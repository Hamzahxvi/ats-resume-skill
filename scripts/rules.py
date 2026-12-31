"""Shared rules, constants, and linters for the ATS 1-page fresh-grad resume pipeline."""

from __future__ import annotations

import re
from datetime import date
from typing import Any

# Typography & page geometry constants (Rule 1)
FONT_NAME = "Arial"
NAME_FONT_PT = 15.0
HEADING_FONT_PT = 10.5
BODY_FONT_PT = 9.5
MARGIN_INCHES = 0.5

PAGE_SIZES_INCHES: dict[str, tuple[float, float]] = {
    "a4": (8.27, 11.69),
    "letter": (8.5, 11.0),
}

# Standard ATS section order (EDUCATION & TECHNICAL SKILLS above WORK EXPERIENCE)
STANDARD_SECTION_ORDER: list[str] = [
    "SUMMARY",
    "EDUCATION",
    "TECHNICAL SKILLS",
    "WORK EXPERIENCE",
    "PROJECTS",
    "CERTIFICATIONS",
    "REFERENCES",
]

REQUIRED_SECTIONS: list[str] = [
    "SUMMARY",
    "EDUCATION",
    "TECHNICAL SKILLS",
    "WORK EXPERIENCE",
]

# Fixed display order for TECHNICAL SKILLS categories (omitting empty categories)
TECHNICAL_SKILLS_CATEGORY_ORDER: list[str] = [
    "Languages",
    "Backend",
    "APIs",
    "Database",
    "Data",
    "Tools",
    "Cloud",
]

TECHNICAL_SKILLS_CATEGORY_RANK: dict[str, int] = {
    "languages": 0,
    "backend": 1,
    "backends": 1,
    "apis": 2,
    "database": 3,
    "data": 4,
    "tools": 5,
    "cloud": 6,
}

# Rule 2: Forbidden content (Hard QA failure if present anywhere)
FORBIDDEN_CONTENT_RULES: list[tuple[str, re.Pattern[str], str]] = [
    (
        "forbidden_cgpa_gpa_pngk",
        re.compile(r"\b(?:cgpa|gpa|pngk)\b", re.IGNORECASE),
        "Forbidden academic score term (CGPA/GPA/PNGK) is not allowed.",
    ),
    (
        "forbidden_scholarship",
        re.compile(r"\b(?:scholarship|scholarships|biasiswa)\b", re.IGNORECASE),
        "Forbidden scholarship/biasiswa mention is not allowed.",
    ),
    (
        "forbidden_pre_university",
        re.compile(
            r"\b(?:kolej\s+matrikulasi|matrikulasi|matriculation|spm)\b",
            re.IGNORECASE,
        ),
        "Forbidden pre-university education (Kolej Matrikulasi/Matriculation/SPM) is not allowed.",
    ),
]

# Rule 3: Short-tenure transparency
SHORT_TENURE_THRESHOLD_MONTHS = 18

MONTH_NAMES: dict[int, str] = {
    1: "January",
    2: "February",
    3: "March",
    4: "April",
    5: "May",
    6: "June",
    7: "July",
    8: "August",
    9: "September",
    10: "October",
    11: "November",
    12: "December",
}

MONTH_NAME_TO_NUM: dict[str, int] = {
    **{name.lower(): num for num, name in MONTH_NAMES.items()},
    **{name[:3].lower(): num for num, name in MONTH_NAMES.items()},
    "sept": 9,
}

# Rule 4: Anti-overclaim linter phrases
ANTI_OVERCLAIM_PHRASES: list[str] = [
    "proven track record",
    "world-class",
    "visionary",
    "spearheaded",
    "production-grade",
    "cutting-edge",
    "revolutionized",
]

ANTI_OVERCLAIM_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    (phrase, re.compile(rf"\b{re.escape(phrase)}\b", re.IGNORECASE))
    for phrase in ANTI_OVERCLAIM_PHRASES
]


def skill_category_rank(category: str) -> int:
    """Return canonical rank for a TECHNICAL SKILLS category (999 if unknown)."""
    return TECHNICAL_SKILLS_CATEGORY_RANK.get(category.strip().lower(), 999)


def get_project_technologies(project: dict[str, Any]) -> list[str]:
    """Return non-empty technology list from a project's technologies or tech_stack field."""
    raw = project.get("technologies") or project.get("tech_stack") or []
    return [str(item).strip() for item in raw if str(item).strip()]


def is_default_references_placeholder(value: Any) -> bool:
    """Return True if references value is empty, omitted, or 'Available upon request'."""
    if value is None:
        return True
    if isinstance(value, str):
        cleaned = re.sub(r"[.\s]+$", "", value.strip().lower())
        return not cleaned or cleaned == "available upon request"
    if isinstance(value, list):
        return len(value) == 0
    return False


def sanitize_filename_segment(text: str) -> str:
    """Sanitize a string for readable cross-platform filenames and folder names."""
    cleaned = re.sub(r'[<>:"/\\|?*&]+', " ", text.strip())
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("._ ")
    return cleaned or "Resume"


def build_job_folder_name(role: str) -> str:
    """Build sanitized per-job output folder name '<Role_Specific>'."""
    return sanitize_filename_segment(role)


def build_default_cv_filename(name: str, role: str) -> str:
    """Build '<Name>_<Role Specific>_CV.docx' with sanitized readable segments."""
    return f"{sanitize_filename_segment(name)}_{sanitize_filename_segment(role)}_CV.docx"


def build_cover_letter_filename(name: str, role: str) -> str:
    """Build '<Name>_<Role Specific>_Cover_Letter.docx'."""
    return f"{sanitize_filename_segment(name)}_{sanitize_filename_segment(role)}_Cover_Letter.docx"


def build_application_email_filename(name: str, role: str) -> str:
    """Build '<Name>_<Role Specific>_Application_Email.txt'."""
    return f"{sanitize_filename_segment(name)}_{sanitize_filename_segment(role)}_Application_Email.txt"


def parse_year_month(value: str) -> tuple[int, int]:
    """Parse 'YYYY-MM' into (year, month)."""
    match = re.fullmatch(r"(\d{4})-(0[1-9]|1[0-2])", value.strip())
    if not match:
        raise ValueError(f"Invalid YYYY-MM date: {value!r}")
    return int(match.group(1)), int(match.group(2))


def compute_duration_months(
    start_date: str,
    end_date: str,
    explicit_months: int | None = None,
    reference_date: date | None = None,
) -> int:
    """Compute work tenure in months. Uses explicit_months if provided."""
    if explicit_months is not None:
        return int(explicit_months)
    sy, sm = parse_year_month(start_date)
    if end_date.strip().lower() == "present":
        ref = reference_date or date.today()
        ey, em = ref.year, ref.month
    else:
        ey, em = parse_year_month(end_date)
    diff = (ey - sy) * 12 + (em - sm)
    return max(1, diff)


def format_month_year(value: str) -> str:
    """Format 'YYYY-MM' as 'Month YYYY' or preserve 'Present'."""
    if value.strip().lower() == "present":
        return "Present"
    year, month = parse_year_month(value)
    return f"{MONTH_NAMES[month]} {year}"


def format_date_range(
    start_date: str,
    end_date: str,
    employment_type: str,
    duration_months: int | None = None,
    reference_date: date | None = None,
) -> str:
    """Format work experience date range with mandatory short-tenure bracket if < 18 months."""
    start_str = format_month_year(start_date)
    end_str = format_month_year(end_date)
    months = compute_duration_months(
        start_date=start_date,
        end_date=end_date,
        explicit_months=duration_months,
        reference_date=reference_date,
    )
    base = f"{start_str} \u2013 {end_str}"
    if months < SHORT_TENURE_THRESHOLD_MONTHS:
        unit = "month" if months == 1 else "months"
        label_type = (employment_type or "Contract").strip()
        return f"{base} ({label_type} for {months} {unit})"
    return base


def find_forbidden_content(text: str) -> list[dict[str, str]]:
    """Return all forbidden-content matches found in text."""
    findings: list[dict[str, str]] = []
    for code, pattern, message in FORBIDDEN_CONTENT_RULES:
        for match in pattern.finditer(text):
            findings.append(
                {
                    "code": code,
                    "match": match.group(0),
                    "message": message,
                }
            )
    return findings


def find_overclaim_phrases(text: str) -> list[dict[str, str]]:
    """Return all bombastic/overclaiming phrases found in text."""
    findings: list[dict[str, str]] = []
    for phrase, pattern in ANTI_OVERCLAIM_PATTERNS:
        for match in pattern.finditer(text):
            findings.append(
                {
                    "code": "anti_overclaim",
                    "phrase": phrase,
                    "match": match.group(0),
                    "message": f"Overclaiming/bombastic phrase detected: {match.group(0)!r}",
                }
            )
    return findings


def count_sentences(text: str) -> int:
    """Count sentences in a summary block cleanly."""
    cleaned = re.sub(r"\s+", " ", text.strip())
    if not cleaned:
        return 0
    parts = [p.strip() for p in re.split(r"(?<=[.!?])(?:\s+|$)", cleaned) if p.strip()]
    return len(parts)


def iter_strings(obj: Any, path: str = "$") -> list[tuple[str, str]]:
    """Recursively collect (json_path, string_value) pairs from a profile dict."""
    results: list[tuple[str, str]] = []
    if isinstance(obj, str):
        results.append((path, obj))
    elif isinstance(obj, dict):
        for key, value in obj.items():
            results.extend(iter_strings(value, f"{path}.{key}"))
    elif isinstance(obj, list):
        for idx, value in enumerate(obj):
            results.extend(iter_strings(value, f"{path}[{idx}]"))
    return results
