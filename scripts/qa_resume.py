"""Strict QA gates for 1-page ATS CV (.docx), Cover Letter (.docx), and Application Email (.txt)."""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from scripts.compile_cover_letter import (
    COVER_LETTER_FONT_NAME,
    COVER_LETTER_FONT_PT,
)
from scripts.compile_resume_docx import estimate_docx_height_pt
from scripts.rules import (
    BODY_FONT_PT,
    FONT_NAME,
    HEADING_FONT_PT,
    MARGIN_INCHES,
    MONTH_NAME_TO_NUM,
    NAME_FONT_PT,
    REQUIRED_SECTIONS,
    SHORT_TENURE_THRESHOLD_MONTHS,
    STANDARD_SECTION_ORDER,
    TECHNICAL_SKILLS_CATEGORY_ORDER,
    count_sentences,
    find_forbidden_content,
    find_overclaim_phrases,
    is_default_references_placeholder,
    skill_category_rank,
)

DATE_RANGE_REGEX = re.compile(
    r"\b(?P<sm>January|February|March|April|May|June|July|August|September|October|November|December|"
    r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\s+(?P<sy>\d{4})\s*[\u2013\u2014-]\s*"
    r"(?:(?P<em>January|February|March|April|May|June|July|August|September|October|November|December|"
    r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\s+(?P<ey>\d{4})|(?P<present>Present))\b",
    re.IGNORECASE,
)

SHORT_TENURE_BRACKET_REGEX = re.compile(
    r"\(\s*[A-Za-z][A-Za-z\s/-]{1,30}\s+(?:for\s+)?\d+\s+months?\s*\)",
    re.IGNORECASE,
)


def _has_bottom_border(paragraph: Any) -> bool:
    return paragraph._p.find(f".//{qn('w:pBdr')}/{qn('w:bottom')}") is not None


def _is_section_heading(paragraph: Any) -> bool:
    text = paragraph.text.strip()
    if not text or not text.isupper():
        return False
    if _has_bottom_border(paragraph):
        return True
    if text in STANDARD_SECTION_ORDER:
        return True
    return False


def _run_font_name(run: Any, doc: Document) -> str:
    if run.font.name:
        return run.font.name
    r_fonts = run._r.find(f".//{qn('w:rFonts')}")
    if r_fonts is not None:
        ascii_font = r_fonts.get(qn("w:ascii"))
        if ascii_font:
            return ascii_font
    normal = doc.styles["Normal"]
    return normal.font.name or ""


def _run_font_size_pt(run: Any, doc: Document) -> float | None:
    if run.font.size is not None:
        return round(run.font.size.pt, 2)
    normal = doc.styles["Normal"]
    if normal.font.size is not None:
        return round(normal.font.size.pt, 2)
    return None


def qa_resume_docx(
    docx_path: Path,
    allow_photo: bool = False,
    reference_date: date | None = None,
) -> dict[str, Any]:
    """Run all ATS, 1-page, section-order, skills-order, projects, references, short-tenure, and tone QA checks."""
    doc = Document(str(docx_path))
    violations: list[dict[str, str]] = []

    def add_violation(code: str, message: str, detail: str = "") -> None:
        entry = {"code": code, "message": message}
        if detail:
            entry["detail"] = detail
        violations.append(entry)

    # 1. Margins check (0.5 in)
    sec = doc.sections[0]
    for side, val in (
        ("top", sec.top_margin.inches),
        ("bottom", sec.bottom_margin.inches),
        ("left", sec.left_margin.inches),
        ("right", sec.right_margin.inches),
    ):
        if abs(val - MARGIN_INCHES) > 0.03:
            add_violation(
                "margin_mismatch",
                f"{side.capitalize()} margin is {val:.2f} in; expected {MARGIN_INCHES:.2f} in.",
            )

    # 2. Structural ATS checks (no text boxes, no tables, no photo by default)
    xml_body = doc.element.body
    if xml_body.findall(f".//{qn('w:txbxContent')}"):
        add_violation("ats_textbox_present", "Text boxes are forbidden in ATS-friendly resumes.")

    if doc.tables:
        add_violation(
            "ats_table_present",
            f"Found {len(doc.tables)} table(s); single-column layout forbids multi-column tables.",
        )

    drawings = xml_body.findall(f".//{qn('w:drawing')}") + xml_body.findall(f".//{qn('w:pict')}")
    if drawings and not allow_photo:
        add_violation(
            "photo_not_allowed",
            "Embedded photo/image detected, but photos are disabled by default (use --include-photo to opt in).",
        )

    # 3. Strict 1-Page Gate (explicit breaks + rendered height estimate)
    explicit_breaks = [
        br
        for br in xml_body.findall(f".//{qn('w:br')}")
        if br.get(qn("w:type")) == "page"
    ]
    if explicit_breaks or xml_body.findall(f".//{qn('w:lastRenderedPageBreak')}"):
        add_violation("exceeds_one_page", "Document contains a page break exceeding 1 page.")

    est_h, max_h = estimate_docx_height_pt(doc)
    if est_h > max_h:
        add_violation(
            "exceeds_one_page",
            f"Estimated content height ({est_h:.1f} pt) exceeds 1-page printable height ({max_h:.1f} pt).",
        )

    all_texts: list[str] = [p.text for p in doc.paragraphs if p.text.strip()]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell.text.strip():
                    all_texts.append(cell.text.strip())
    full_text = "\n".join(all_texts)

    # 4. Forbidden Content Gate
    for finding in find_forbidden_content(full_text):
        add_violation(finding["code"], finding["message"], detail=finding["match"])

    # 5. Anti-Overclaim Linter Gate
    for finding in find_overclaim_phrases(full_text):
        add_violation(finding["code"], finding["message"], detail=finding["phrase"])

    # 6. Typography, Section Order, Projects, Skills Order, Summary, Short-Tenure & References Gates
    headings: list[str] = []
    sections_paragraphs: dict[str, list[Any]] = {}
    current_section: str | None = None
    first_text_paragraph_seen = False

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue

        is_heading = _is_section_heading(p)

        for r in p.runs:
            if not r.text.strip():
                continue
            fname = _run_font_name(r, doc)
            fsize = _run_font_size_pt(r, doc)
            if fname.lower() != FONT_NAME.lower():
                add_violation(
                    "font_family_mismatch",
                    f"Non-Arial font detected ({fname!r}); Arial is required.",
                    detail=text[:60],
                )
            if not first_text_paragraph_seen:
                if fsize != NAME_FONT_PT or not r.bold:
                    add_violation(
                        "name_typography_mismatch",
                        f"Header Name must be {NAME_FONT_PT}pt Bold Arial (got {fsize}pt, bold={r.bold}).",
                    )
            elif is_heading:
                if fsize != HEADING_FONT_PT or not r.bold:
                    add_violation(
                        "heading_typography_mismatch",
                        f"Section heading {text!r} must be {HEADING_FONT_PT}pt Bold ALL-CAPS Arial.",
                    )
            else:
                if fsize != BODY_FONT_PT:
                    add_violation(
                        "body_typography_mismatch",
                        f"Body text must be {BODY_FONT_PT}pt Arial (got {fsize}pt).",
                        detail=text[:60],
                    )

        if not first_text_paragraph_seen:
            first_text_paragraph_seen = True

        if is_heading:
            if not _has_bottom_border(p):
                add_violation(
                    "heading_missing_border",
                    f"Section heading {text!r} is missing a thin bottom border.",
                )
            headings.append(text)
            current_section = text
            sections_paragraphs.setdefault(current_section, [])
        elif current_section is not None:
            sections_paragraphs[current_section].append(p)

    # Required sections & exact canonical order (SUMMARY -> EDUCATION -> TECHNICAL SKILLS -> WORK EXPERIENCE -> PROJECTS -> CERTIFICATIONS -> REFERENCES)
    for req in REQUIRED_SECTIONS:
        if req not in headings:
            add_violation("missing_required_section", f"Missing required section: {req}")

    known_headings = [h for h in headings if h in STANDARD_SECTION_ORDER]
    expected_order = [h for h in STANDARD_SECTION_ORDER if h in known_headings]
    if known_headings != expected_order:
        add_violation(
            "section_order_mismatch",
            f"Sections out of standard ATS order: got {known_headings}, expected {expected_order}.",
        )

    # Explicit check: TECHNICAL SKILLS must appear immediately before WORK EXPERIENCE
    if "TECHNICAL SKILLS" in headings and "WORK EXPERIENCE" in headings:
        if headings.index("TECHNICAL SKILLS") + 1 != headings.index("WORK EXPERIENCE"):
            add_violation(
                "skills_not_before_work_experience",
                "TECHNICAL SKILLS must appear immediately before WORK EXPERIENCE.",
            )

    # PROJECTS technical-skills presence check
    project_paras = sections_paragraphs.get("PROJECTS", [])
    if project_paras:
        project_headers = [p.text.strip() for p in project_paras if not p.text.strip().startswith("\u2022")]
        for hdr in project_headers:
            if "tech:" not in hdr.lower() and "|" not in hdr:
                add_violation(
                    "project_missing_tech_stack",
                    "Project entry in PROJECTS must list its technical skills/stack inline or via 'Tech:'.",
                    detail=hdr,
                )

    # TECHNICAL SKILLS fixed category ordering check
    skills_paras = sections_paragraphs.get("TECHNICAL SKILLS", [])
    found_skill_categories: list[str] = []
    for p in skills_paras:
        line = p.text.strip()
        if ":" in line:
            cat = line.split(":", 1)[0].strip()
            found_skill_categories.append(cat)

    ranks = [skill_category_rank(c) for c in found_skill_categories]
    if ranks != sorted(ranks):
        add_violation(
            "skills_category_order_mismatch",
            f"TECHNICAL SKILLS categories must follow exact order {TECHNICAL_SKILLS_CATEGORY_ORDER} "
            f"(got {found_skill_categories}).",
        )

    # REFERENCES omission check
    if "REFERENCES" in headings:
        ref_paras = sections_paragraphs.get("REFERENCES", [])
        ref_text = " ".join(p.text.strip() for p in ref_paras if p.text.strip())
        if is_default_references_placeholder(ref_text):
            add_violation(
                "default_references_not_omitted",
                "REFERENCES section must be omitted when empty or 'Available upon request'.",
                detail=ref_text,
            )

    # Summary tone / conciseness gate (2 grounded sentences)
    summary_paras = sections_paragraphs.get("SUMMARY", [])
    summary_text = " ".join(p.text.strip() for p in summary_paras if p.text.strip())
    if summary_text:
        sent_count = count_sentences(summary_text)
        word_count = len(summary_text.split())
        if sent_count != 2:
            add_violation(
                "summary_sentence_count",
                f"SUMMARY must be exactly 2 concise sentences (found {sent_count}).",
            )
        if word_count > 75:
            add_violation(
                "summary_too_long",
                f"SUMMARY is too verbose ({word_count} words; max 75 words for concise 1-page tone).",
            )

    # Short-tenure transparency gate in WORK EXPERIENCE
    work_paras = sections_paragraphs.get("WORK EXPERIENCE", [])
    ref = reference_date or date.today()
    for p in work_paras:
        line = p.text.strip()
        match = DATE_RANGE_REGEX.search(line)
        if not match:
            continue
        sm = MONTH_NAME_TO_NUM[match.group("sm").lower()]
        sy = int(match.group("sy"))
        if match.group("present"):
            em, ey = ref.month, ref.year
        else:
            em = MONTH_NAME_TO_NUM[match.group("em").lower()]
            ey = int(match.group("ey"))
        months = max(1, (ey - sy) * 12 + (em - sm))
        if months < SHORT_TENURE_THRESHOLD_MONTHS:
            if not SHORT_TENURE_BRACKET_REGEX.search(line):
                add_violation(
                    "missing_short_tenure_label",
                    f"Work experience date range under 18 months ({months} months) is missing a "
                    "clear bracketed label such as '(Internship for 4 months)' or '(Contract for 3 months)'.",
                    detail=line,
                )

    return {
        "passed": len(violations) == 0,
        "violation_count": len(violations),
        "violations": violations,
        "metrics": {
            "estimated_height_pt": est_h,
            "printable_height_pt": max_h,
            "page_fill_pct": round((est_h / max_h) * 100.0, 1) if max_h else 0.0,
            "sections_found": headings,
            "skill_categories_found": found_skill_categories,
            "table_count": len(doc.tables),
            "drawing_count": len(drawings),
        },
    }


def qa_cover_letter_docx(
    docx_path: Path,
    expected_role: str | None = None,
    expected_company: str | None = None,
    expected_job_source: str | None = None,
) -> dict[str, Any]:
    """Run QA checks on a formal 1-page Malaysian Cover Letter (.docx) in Times New Roman 11pt."""
    doc = Document(str(docx_path))
    violations: list[dict[str, str]] = []

    def add_violation(code: str, message: str, detail: str = "") -> None:
        entry = {"code": code, "message": message}
        if detail:
            entry["detail"] = detail
        violations.append(entry)

    # 1. Margins check (0.8 in - 1.0 in)
    sec = doc.sections[0]
    for side, val in (
        ("top", sec.top_margin.inches),
        ("bottom", sec.bottom_margin.inches),
        ("left", sec.left_margin.inches),
        ("right", sec.right_margin.inches),
    ):
        if val < 0.78 or val > 1.03:
            add_violation(
                "margin_mismatch",
                f"Cover letter {side} margin is {val:.2f} in; expected 0.80–1.00 in.",
            )

    xml_body = doc.element.body
    if xml_body.findall(f".//{qn('w:txbxContent')}"):
        add_violation("ats_textbox_present", "Text boxes are forbidden in cover letters.")
    if doc.tables:
        add_violation("ats_table_present", "Tables are forbidden in single-column cover letters.")

    explicit_breaks = [
        br for br in xml_body.findall(f".//{qn('w:br')}") if br.get(qn("w:type")) == "page"
    ]
    if explicit_breaks or xml_body.findall(f".//{qn('w:lastRenderedPageBreak')}"):
        add_violation("exceeds_one_page", "Cover letter contains a page break exceeding 1 page.")

    est_h, max_h = estimate_docx_height_pt(doc)
    if est_h > max_h:
        add_violation(
            "exceeds_one_page",
            f"Cover letter height ({est_h:.1f} pt) exceeds 1-page printable height ({max_h:.1f} pt).",
        )

    # 2. Typography (Times New Roman 11pt), horizontal divider, bold ALL-CAPS subject, justified body paragraphs
    has_sender_divider = False
    has_bold_caps_subject = False
    numbered_found: list[str] = []

    for p in doc.paragraphs:
        text = p.text.strip()
        if _has_bottom_border(p):
            has_sender_divider = True
        if not text:
            continue

        for r in p.runs:
            if not r.text.strip():
                continue
            fname = _run_font_name(r, doc)
            fsize = _run_font_size_pt(r, doc)
            if fname.lower() != COVER_LETTER_FONT_NAME.lower():
                add_violation(
                    "font_family_mismatch",
                    f"Cover letter must use {COVER_LETTER_FONT_NAME} (found {fname!r}).",
                    detail=text[:60],
                )
            if fsize != COVER_LETTER_FONT_PT:
                add_violation(
                    "font_size_mismatch",
                    f"Cover letter must use {COVER_LETTER_FONT_PT}pt (found {fsize}pt).",
                    detail=text[:60],
                )

        if (
            text.isupper()
            and (text.startswith("APPLICATION FOR ") or text.startswith("PERMOHONAN JAWATAN"))
            and any(r.bold for r in p.runs if r.text.strip())
        ):
            has_bold_caps_subject = True

        # Check justified alignment on opening & numbered body paragraphs 2. through 6.
        num_match = re.match(r"^([2-6])\.\s+", text)
        is_opening = (
            "respectfully refer to the matter above" in text.lower()
            or "perkara di atas adalah dengan segala hormatnya dirujuk" in text.lower()
        )
        if num_match:
            numbered_found.append(num_match.group(1))
        if num_match or is_opening:
            if p.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY:
                add_violation(
                    "cover_letter_not_justified",
                    "Cover letter body paragraphs must be justified.",
                    detail=text[:60],
                )

    if not has_sender_divider:
        add_violation(
            "cover_letter_missing_divider",
            "Cover letter must include a thin black horizontal line below the top sender block.",
        )
    if not has_bold_caps_subject:
        add_violation(
            "cover_letter_missing_subject",
            "Cover letter must include a bold ALL-CAPS subject line (e.g., 'APPLICATION FOR <ROLE>').",
        )
    if numbered_found != ["2", "3", "4", "5", "6"]:
        add_violation(
            "cover_letter_missing_numbered_paragraphs",
            f"Cover letter must contain numbered paragraphs 2. through 6. in order (found {numbered_found}).",
        )

    full_text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    lower_text = full_text.lower()

    if expected_role and expected_role.lower() not in lower_text:
        add_violation(
            "cover_letter_missing_role",
            f"Cover letter does not mention target role {expected_role!r}.",
        )
    if expected_company and expected_company.lower() not in lower_text:
        add_violation(
            "cover_letter_missing_company",
            f"Cover letter does not mention target company {expected_company!r}.",
        )
    if "advertised on " not in lower_text and "diiklankan di " not in lower_text:
        add_violation(
            "cover_letter_missing_job_source",
            "Cover letter paragraph 3 must state where the job was advertised (e.g., 'as advertised on LinkedIn').",
        )
    elif expected_job_source and expected_job_source.lower() not in lower_text:
        add_violation(
            "cover_letter_job_source_mismatch",
            f"Cover letter does not mention expected job source {expected_job_source!r}.",
        )

    # Reject stacked parentheticals like '(Internship for 4 months) (Expected February 2027)'
    if re.search(r"\)\s*\(", full_text):
        add_violation(
            "cover_letter_stacked_parentheticals",
            "Cover letter contains stacked parentheticals ') ('; combine or omit redundant parentheses.",
        )

    # Reject raw past-tense verb after 'experience in' (e.g., 'in added', 'in built', 'in wrote')
    bad_gerund = re.search(
        r"\bexperience in\s+(added|built|wrote|designed|optimized|automated|cleaned|developed|created|implemented)\b",
        lower_text,
    )
    if bad_gerund:
        add_violation(
            "cover_letter_grammar_gerund",
            f"Cover letter paragraph 4 uses raw past-tense verb after 'experience in': {bad_gerund.group(0)!r}.",
        )

    for finding in find_forbidden_content(full_text):
        add_violation(finding["code"], finding["message"], detail=finding["match"])
    for finding in find_overclaim_phrases(full_text):
        add_violation(finding["code"], finding["message"], detail=finding["phrase"])

    return {
        "passed": len(violations) == 0,
        "violation_count": len(violations),
        "violations": violations,
        "metrics": {
            "estimated_height_pt": est_h,
            "printable_height_pt": max_h,
            "page_fill_pct": round((est_h / max_h) * 100.0, 1) if max_h else 0.0,
            "numbered_paragraphs": numbered_found,
        },
    }


def qa_application_email_txt(
    email_path: Path,
    expected_role: str | None = None,
    expected_name: str | None = None,
) -> dict[str, Any]:
    """Run QA checks on a plain-text Application Email (.txt)."""
    content = email_path.read_text(encoding="utf-8")
    lines = [line.strip() for line in content.splitlines() if line.strip()]
    violations: list[dict[str, str]] = []

    def add_violation(code: str, message: str, detail: str = "") -> None:
        entry = {"code": code, "message": message}
        if detail:
            entry["detail"] = detail
        violations.append(entry)

    if not lines or not lines[0].lower().startswith("subject:"):
        add_violation("email_missing_subject", "Application email must begin with a 'Subject:' line.")
    else:
        subject_line = lines[0]
        if expected_role and expected_role.lower() not in subject_line.lower():
            add_violation(
                "email_subject_missing_role",
                f"Email Subject line must mention target role {expected_role!r}.",
                detail=subject_line,
            )
        if expected_name and expected_name.lower() not in subject_line.lower():
            add_violation(
                "email_subject_missing_name",
                f"Email Subject line must mention candidate name {expected_name!r}.",
                detail=subject_line,
            )

    body_lines = lines[1:]
    if len(body_lines) > 8:
        add_violation(
            "email_too_long",
            f"Application email body should be short and scannable (found {len(body_lines)} non-empty lines).",
        )

    lower_all = content.lower()
    if "cv" not in lower_all or "cover letter" not in lower_all:
        add_violation(
            "email_missing_attachment_note",
            "Application email must note that both the CV and cover letter are attached.",
        )

    for finding in find_forbidden_content(content):
        add_violation(finding["code"], finding["message"], detail=finding["match"])
    for finding in find_overclaim_phrases(content):
        add_violation(finding["code"], finding["message"], detail=finding["phrase"])

    return {
        "passed": len(violations) == 0,
        "violation_count": len(violations),
        "violations": violations,
        "metrics": {
            "body_line_count": len(body_lines),
        },
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Run strict ATS & fresh-grad QA gates on a .docx resume.")
    parser.add_argument("--docx", required=True, type=Path)
    parser.add_argument("--allow-photo", action="store_true")
    parser.add_argument("--json", action="store_true", dest="as_json")
    args = parser.parse_args(argv)

    result = qa_resume_docx(args.docx, allow_photo=args.allow_photo)
    if args.as_json:
        print(json.dumps(result, indent=2))
    else:
        status = "PASS" if result["passed"] else "FAIL"
        print(
            f"QA {status}: {result['violation_count']} violation(s) | "
            f"Page fill: {result['metrics']['page_fill_pct']}% "
            f"({result['metrics']['estimated_height_pt']}/{result['metrics']['printable_height_pt']} pt)"
        )
        for v in result["violations"]:
            detail = f" [{v['detail']}]" if v.get("detail") else ""
            print(f"  - ({v['code']}) {v['message']}{detail}")
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
