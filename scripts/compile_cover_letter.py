"""Compile a 1-page formal Malaysian Cover Letter (.docx) in Times New Roman 11pt."""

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
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from scripts.compile_resume_docx import estimate_docx_height_pt
from scripts.rules import (
    PAGE_SIZES_INCHES,
    SHORT_TENURE_THRESHOLD_MONTHS,
    compute_duration_months,
    format_month_year,
)

COVER_LETTER_FONT_NAME = "Times New Roman"
COVER_LETTER_FONT_PT = 11.0
COVER_LETTER_MARGIN_INCHES = 0.85

# Past-tense resume action verbs -> natural gerunds for "experience in <gerund>..."
PAST_TO_GERUND: dict[str, str] = {
    "added": "adding",
    "analyzed": "analyzing",
    "analysed": "analysing",
    "assisted": "assisting",
    "automated": "automating",
    "built": "building",
    "cleaned": "cleaning",
    "collaborated": "collaborating",
    "configured": "configuring",
    "containerized": "containerizing",
    "coordinated": "coordinating",
    "created": "creating",
    "debugged": "debugging",
    "delivered": "delivering",
    "deployed": "deploying",
    "designed": "designing",
    "developed": "developing",
    "documented": "documenting",
    "engineered": "engineering",
    "enhanced": "enhancing",
    "fixed": "fixing",
    "implemented": "implementing",
    "improved": "improving",
    "integrated": "integrating",
    "led": "leading",
    "maintained": "maintaining",
    "managed": "managing",
    "migrated": "migrating",
    "monitored": "monitoring",
    "optimized": "optimizing",
    "optimised": "optimising",
    "organized": "organizing",
    "performed": "performing",
    "prepared": "preparing",
    "provided": "providing",
    "reconciled": "reconciling",
    "reduced": "reducing",
    "refactored": "refactoring",
    "resolved": "resolving",
    "reviewed": "reviewing",
    "set": "setting",
    "streamlined": "streamlining",
    "supported": "supporting",
    "tested": "testing",
    "trained": "training",
    "troubleshot": "troubleshooting",
    "updated": "updating",
    "verified": "verifying",
    "wrote": "writing",
}


def _verb_to_gerund(word: str) -> str:
    lower = word.lower()
    if lower in PAST_TO_GERUND:
        return PAST_TO_GERUND[lower]
    if lower.endswith("ing"):
        return lower
    if lower.endswith("ied") and len(lower) > 4:
        return lower[:-3] + "ying"
    if lower.endswith("ed") and len(lower) > 3:
        stem = lower[:-2]
        if stem.endswith(("at", "iz", "is", "ur", "ut", "ag", "at", "od", "iv")):
            return stem + "ing"
        return stem + "ing"
    return lower


def normalize_bullet_to_gerund_phrase(sentence: str) -> str:
    """Convert a past-tense resume bullet into a clean gerund phrase for 'experience in ...'."""
    cleaned = sentence.strip().rstrip(".")
    if not cleaned:
        return cleaned

    tokens = cleaned.split()
    first_lower = tokens[0].lower()

    # Handle compound past-tense verbs like "Built and maintained ..." or "Cleaned and reconciled ..."
    if (
        len(tokens) >= 3
        and tokens[1].lower() == "and"
        and (first_lower in PAST_TO_GERUND or first_lower.endswith("ed"))
        and (tokens[2].lower() in PAST_TO_GERUND or tokens[2].lower().endswith("ed"))
    ):
        tokens[0] = _verb_to_gerund(tokens[0])
        tokens[2] = _verb_to_gerund(tokens[2])
        return " ".join(tokens)

    if first_lower in PAST_TO_GERUND or first_lower.endswith("ed"):
        tokens[0] = _verb_to_gerund(tokens[0])
        return " ".join(tokens)

    # Lowercase ordinary starting word while preserving acronyms (e.g. SQL, API)
    if len(tokens[0]) > 1 and tokens[0][0].isupper() and tokens[0][1].islower():
        tokens[0] = tokens[0][0].lower() + tokens[0][1:]
    return " ".join(tokens)


def _set_letter_run_font(
    run: Any,
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.font.name = COVER_LETTER_FONT_NAME
    run.font.size = Pt(COVER_LETTER_FONT_PT)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), COVER_LETTER_FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), COVER_LETTER_FONT_NAME)
    r_fonts.set(qn("w:cs"), COVER_LETTER_FONT_NAME)


def _add_black_bottom_border(paragraph: Any, sz: str = "6") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), "000000")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def select_top_highlights(
    profile: dict[str, Any],
    jd_report: dict[str, Any] | None = None,
    limit: int = 2,
) -> list[str]:
    """Select the top JD-matched experience and project bullets."""
    scored: list[tuple[int, int, str]] = []
    idx = 0
    if jd_report and jd_report.get("bullet_ranking"):
        for role_entry in jd_report["bullet_ranking"]:
            for item in role_entry.get("kept", []):
                scored.append((int(item.get("score", 0)), idx, item["bullet"].strip()))
                idx += 1

    projects = profile.get("projects") or []
    if projects:
        top_proj_bullets = projects[0].get("bullets") or []
        if top_proj_bullets:
            proj_bullet = top_proj_bullets[0].strip()
            proj_score = 0
            if jd_report and jd_report.get("project_ranking"):
                proj_score = int(jd_report["project_ranking"][0].get("score", 0))
            scored.append((proj_score, idx, proj_bullet))

    if scored:
        scored.sort(key=lambda x: (-x[0], x[1]))
        seen: set[str] = set()
        picked: list[str] = []
        for _, _, text in scored:
            if text not in seen:
                seen.add(text)
                picked.append(text)
            if len(picked) >= limit:
                break
        return picked

    bullets: list[str] = []
    for role in profile.get("work_experience", []):
        for b in role.get("bullets", []):
            bullets.append(b.strip())
            if len(bullets) >= limit:
                return bullets
    return bullets


def _format_latest_role_summary(role: dict[str, Any]) -> tuple[str, str]:
    """Return (role_clause_with_short_tenure_bracket, end_label)."""
    title = role["title"].strip()
    company = role["company"].strip()
    start_str = format_month_year(role["start_date"])
    end_raw = role["end_date"].strip()
    end_str = format_month_year(end_raw)

    months = compute_duration_months(
        start_date=role["start_date"],
        end_date=end_raw,
        explicit_months=role.get("duration_months"),
    )
    bracket = ""
    if months < SHORT_TENURE_THRESHOLD_MONTHS:
        unit = "month" if months == 1 else "months"
        emp_type = (role.get("employment_type") or "Contract").strip()
        bracket = f" ({emp_type} for {months} {unit})"

    return f"{title} role at {company} from {start_str} to {end_str}{bracket}", end_str


def compile_cover_letter_docx(
    profile: dict[str, Any],
    output_path: Path,
    target_role: str | None = None,
    target_company: str | None = None,
    target_location: str | None = None,
    recruiter_name: str | None = None,
    job_source: str | None = None,
    job_posted_date: str | None = None,
    language: str = "en",
    jd_report: dict[str, Any] | None = None,
    page_size: str = "a4",
    letter_date: date | None = None,
) -> dict[str, Any]:
    """Compile a 1-page formal Malaysian Cover Letter (.docx) in Times New Roman 11pt."""
    doc = Document()
    is_bm = language.strip().lower() in {"bm", "ms", "malay"}

    width_in, height_in = PAGE_SIZES_INCHES.get(page_size.lower(), PAGE_SIZES_INCHES["a4"])
    section = doc.sections[0]
    section.page_width = Inches(width_in)
    section.page_height = Inches(height_in)
    section.top_margin = Inches(COVER_LETTER_MARGIN_INCHES)
    section.bottom_margin = Inches(COVER_LETTER_MARGIN_INCHES)
    section.left_margin = Inches(COVER_LETTER_MARGIN_INCHES)
    section.right_margin = Inches(COVER_LETTER_MARGIN_INCHES)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = COVER_LETTER_FONT_NAME
    normal_style.font.size = Pt(COVER_LETTER_FONT_PT)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(4)
    normal_style.paragraph_format.line_spacing = 1.08

    header = profile["header"]
    full_name = header["name"].strip()
    role = (target_role or header.get("target_title") or "Junior Engineer").strip()
    company = (target_company or "").strip()
    company_addr = (target_location or "Malaysia").strip().rstrip(".")
    location = (header.get("location") or "").strip()
    transport = (header.get("transport") or "").strip()
    phone = (header.get("phone") or "").strip()
    email = (header.get("email") or "").strip()

    source = (job_source or profile.get("job_source") or "your online job portal").strip()
    posted_date = (job_posted_date or profile.get("job_posted_date") or "").strip()

    def add_line(
        text: str,
        bold: bool = False,
        justify: bool = False,
        space_before: float = 0.0,
        space_after: float = 2.0,
        bottom_border: bool = False,
    ) -> Any:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.08
        if justify:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run(text)
        _set_letter_run_font(r, bold=bold)
        if bottom_border:
            _add_black_bottom_border(p)
        return p

    # --- TOP SENDER BLOCK ---
    today_str = (letter_date or date.today()).strftime("%d %B %Y")
    date_prefix = "Tarikh" if is_bm else "Date"
    add_line(f"{date_prefix}: {today_str}", space_after=1.0)
    add_line(full_name, space_after=1.0)
    addr_line = f"{location} | {transport}" if (location and transport) else (location or transport)
    if addr_line:
        add_line(addr_line, space_after=1.0)
    add_line(
        f"Tel: {phone}    Email: {email}",
        space_after=6.0,
        bottom_border=True,
    )

    # --- RECIPIENT BLOCK ---
    if recruiter_name:
        recipient_head = f"{recruiter_name.strip()},"
    else:
        recipient_head = "Unit Sumber Manusia," if is_bm else "Human Resources Department,"
    add_line(recipient_head, space_before=4.0, space_after=1.0)
    if company:
        add_line(f"{company},", space_after=1.0)
    add_line(f"{company_addr}.", space_after=8.0)

    # --- SALUTATION ---
    if recruiter_name:
        salutation = f"Tuan/Puan {recruiter_name.strip()}," if is_bm else f"Dear {recruiter_name.strip()},"
    else:
        salutation = "Tuan/Puan," if is_bm else "Dear Sir/Madam,"
    add_line(salutation, space_after=6.0)

    # --- SUBJECT LINE ---
    if is_bm:
        add_line("Perkara:", space_after=1.0)
        add_line(f"PERMOHONAN JAWATAN SEBAGAI {role.upper()}", bold=True, space_after=6.0)
    else:
        add_line("Subject:", space_after=1.0)
        add_line(f"APPLICATION FOR {role.upper()}", bold=True, space_after=6.0)

    # --- OPENING (UNNUMBERED) ---
    opening_text = (
        "Perkara di atas adalah dengan segala hormatnya dirujuk."
        if is_bm
        else "I respectfully refer to the matter above."
    )
    add_line(opening_text, justify=True, space_after=6.0)

    # --- PARAGRAPH 2: Full name, degree, university ---
    edu = (profile.get("education") or [{}])[0]
    degree = edu.get("degree", "Computer Science").strip()
    university = edu.get("institution", "my university").strip()
    grad_date = edu.get("graduation_date", "").strip()

    if is_bm:
        p2_text = (
            f"2.    Untuk makluman pihak Tuan/Puan, saya {full_name}, pelajar program "
            f"{degree} dari {university}."
        )
    else:
        p2_text = (
            f"2.    For your information, my name is {full_name}, and I am a {degree} "
            f"student from {university}."
        )
    add_line(p2_text, justify=True, space_after=6.0)

    # --- PARAGRAPH 3: Graduation / internship completion (no stacked parentheticals), role, and job source ---
    work_list = profile.get("work_experience") or []
    if work_list:
        latest_clause, end_label = _format_latest_role_summary(work_list[0])
        avail_after = end_label if end_label.lower() != "present" else (grad_date or "graduation")
    else:
        latest_clause = ""
        avail_after = grad_date or "graduation"

    if is_bm:
        source_clause = (
            f"seperti yang diiklankan di {source} pada {posted_date}"
            if posted_date
            else f"seperti yang diiklankan di {source}"
        )
        grad_clause = f" ({grad_date})" if grad_date else ""
        p3_text = (
            f"3.    Saya akan menamatkan pengajian{grad_clause} dan ingin memohon jawatan "
            f"{role} {source_clause}."
        )
    else:
        source_clause = (
            f"as advertised on {source} on {posted_date}"
            if posted_date
            else f"as advertised on {source}"
        )
        # Never stack two parentheticals like '(Internship for 4 months) (Expected February 2027)'
        if latest_clause:
            completion_clause = f"Following my {latest_clause}, I"
        elif grad_date:
            completion_clause = f"Upon completing my degree ({grad_date}), I"
        else:
            completion_clause = "Upon completing my degree, I"
        company_clause = f" at {company}" if company else ""
        p3_text = (
            f"3.    {completion_clause} would like to apply for the {role} position{company_clause} "
            f"{source_clause}."
        )
    add_line(p3_text, justify=True, space_after=6.0)

    # --- PARAGRAPH 4: Attached CV + clean gerund-normalized JD-matched internship/project experience ---
    highlights = select_top_highlights(profile, jd_report=jd_report, limit=2)
    if highlights:
        gerund_phrases = [normalize_bullet_to_gerund_phrase(h) for h in highlights]
        summary_work = "; and ".join(gerund_phrases) + "."
    else:
        summary_work = "building, testing, and maintaining software systems."

    if is_bm:
        p4_text = (
            f"4.    Bersama-sama ini saya lampirkan resume (CV) untuk rujukan pihak Tuan/Puan. "
            f"Melalui latihan industri dan projek teknikal, saya memperoleh pengalaman praktikal "
            f"dalam {summary_work}"
        )
    else:
        p4_text = (
            f"4.    Enclosed is my CV for your review. Through my internship and project work, "
            f"I gained hands-on experience in {summary_work}"
        )
    add_line(p4_text, justify=True, space_after=6.0)

    # --- PARAGRAPH 5: Current status, availability/notice period for interviews, transport/commute ---
    commute_clause = ""
    if location and transport:
        commute_clause = (
            f" Saya menetap di {location} dan mempunyai {transport} untuk hadir bekerja atau ditemu duga."
            if is_bm
            else f" I am based in {location} with {transport}, enabling reliable commute for interviews and onsite or hybrid work."
        )
    elif transport:
        commute_clause = (
            f" Saya mempunyai {transport} untuk kemudahan perjalanan."
            if is_bm
            else f" I have {transport} for reliable daily commute."
        )

    if is_bm:
        p5_text = (
            f"5.    Saya sedang aktif mencari peluang kerjaya sepenuh masa, sedia mula bekerja selepas "
            f"{avail_after}, dan bersedia menghadiri sesi temu duga pada bila-bila masa yang sesuai.{commute_clause}"
        )
    else:
        p5_text = (
            f"5.    I am actively seeking a full-time opportunity, available to start after {avail_after}, "
            f"and available for an interview at short notice.{commute_clause}"
        )
    add_line(p5_text, justify=True, space_after=6.0)

    # --- PARAGRAPH 6: Polite closing ---
    if is_bm:
        p6_text = (
            "6.    Saya amat berharap permohonan ini mendapat pertimbangan yang sewajarnya daripada "
            "pihak Tuan/Puan, dan saya dahului dengan ucapan terima kasih atas maklum balas yang diberikan."
        )
    else:
        p6_text = (
            "6.    I hope my application receives your favorable consideration, and I thank you in advance "
            "for your kind response. If you know of any suitable opportunities or would like to connect, "
            "I would truly appreciate your support."
        )
    add_line(p6_text, justify=True, space_after=10.0)

    # --- SIGN-OFF ---
    add_line("Sekian." if is_bm else "Thank you.", space_after=6.0)
    add_line("Yang Benar," if is_bm else "Yours sincerely,", space_after=24.0)
    add_line("______________________________", space_after=2.0)
    add_line(full_name, space_after=0.0)

    est_h, max_h = estimate_docx_height_pt(doc)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return {
        "output_path": str(output_path),
        "estimated_height_pt": est_h,
        "printable_height_pt": max_h,
        "page_fill_pct": round((est_h / max_h) * 100.0, 1) if max_h else 0.0,
        "job_source": source,
        "language": "bm" if is_bm else "en",
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Compile 1-page formal Malaysian Cover Letter (.docx).")
    parser.add_argument("--profile", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--role", default=None)
    parser.add_argument("--company", default=None)
    parser.add_argument("--location", default=None)
    parser.add_argument("--recruiter", default=None)
    parser.add_argument("--job-source", default=None)
    parser.add_argument("--job-posted-date", default=None)
    parser.add_argument("--lang", choices=["en", "bm"], default="en")
    parser.add_argument("--page-size", choices=["a4", "letter"], default="a4")
    args = parser.parse_args(argv)

    profile = json.loads(args.profile.read_text(encoding="utf-8"))
    metrics = compile_cover_letter_docx(
        profile=profile,
        output_path=args.out,
        target_role=args.role,
        target_company=args.company,
        target_location=args.location,
        recruiter_name=args.recruiter,
        job_source=args.job_source,
        job_posted_date=args.job_posted_date,
        language=args.lang,
        page_size=args.page_size,
    )
    print(json.dumps(metrics, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
