"""Compile a validated (and optionally JD-tailored) profile into a 1-page ATS .docx."""

from __future__ import annotations

import argparse
import copy
import json
import math
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from scripts.rules import (
    BODY_FONT_PT,
    FONT_NAME,
    HEADING_FONT_PT,
    MARGIN_INCHES,
    NAME_FONT_PT,
    PAGE_SIZES_INCHES,
    format_date_range,
    get_project_technologies,
    is_default_references_placeholder,
    skill_category_rank,
)


def _set_run_font(
    run: Any,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    color_rgb: tuple[int, int, int] = (17, 17, 17),
) -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), FONT_NAME)
    r_fonts.set(qn("w:cs"), FONT_NAME)


def _add_bottom_border(paragraph: Any, color_hex: str = "333333", sz: str = "4") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def _add_section_heading(doc: Document, title: str) -> Any:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.keep_with_next = True
    run = p.add_run(title.upper())
    _set_run_font(run, size_pt=HEADING_FONT_PT, bold=True)
    _add_bottom_border(p)
    return p


def estimate_docx_height_pt(doc: Document) -> tuple[float, float]:
    """Return (estimated_content_height_pt, printable_page_height_pt) for a single-column .docx."""
    section = doc.sections[0]
    page_w_pt = section.page_width.pt
    page_h_pt = section.page_height.pt
    left_m = section.left_margin.pt
    right_m = section.right_margin.pt
    top_m = section.top_margin.pt
    bottom_m = section.bottom_margin.pt

    printable_w_pt = max(72.0, page_w_pt - left_m - right_m)
    printable_h_pt = max(72.0, page_h_pt - top_m - bottom_m)

    total_h = 0.0
    for p in doc.paragraphs:
        pf = p.paragraph_format
        space_before = pf.space_before.pt if pf.space_before is not None else 0.0
        space_after = pf.space_after.pt if pf.space_after is not None else 0.0
        left_indent = pf.left_indent.pt if pf.left_indent is not None else 0.0
        avail_w = max(72.0, printable_w_pt - left_indent)

        drawings = p._p.findall(f".//{qn('w:drawing')}")
        if drawings and not p.text.strip():
            total_h += 0.85 * 72.0 + space_before + space_after
            continue

        font_pt = BODY_FONT_PT
        for r in p.runs:
            if r.text and r.font.size is not None:
                font_pt = max(font_pt, r.font.size.pt)

        line_spacing = pf.line_spacing if isinstance(pf.line_spacing, (int, float)) else 1.08
        line_h = font_pt * line_spacing * 1.15

        text = p.text or ""
        if not text.strip():
            lines = 1
        else:
            avg_char_w = font_pt * (0.56 if font_pt >= HEADING_FONT_PT else 0.50)
            chars_per_line = max(20, int(avail_w / avg_char_w))
            lines = 0
            for raw_line in text.splitlines() or [""]:
                lines += max(1, math.ceil(len(raw_line) / chars_per_line))

        has_border = p._p.find(f".//{qn('w:pBdr')}/{qn('w:bottom')}") is not None
        border_h = 2.0 if has_border else 0.0

        total_h += space_before + (lines * line_h) + space_after + border_h

    return round(total_h, 1), round(printable_h_pt, 1)


def render_cv_header(
    doc: Document,
    header: dict[str, Any],
    include_photo: bool = False,
    add_divider: bool = False,
) -> None:
    """Render standard single-column Arial header shared by CV and Cover Letter."""
    if include_photo and header.get("photo_path"):
        photo_file = Path(header["photo_path"])
        if photo_file.is_file():
            p_img = doc.add_paragraph()
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(2)
            p_img.add_run().add_picture(str(photo_file), width=Inches(0.85))

    p_name = doc.add_paragraph()
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(1)
    p_name.paragraph_format.line_spacing = 1.05
    r_name = p_name.add_run(header["name"].strip())
    _set_run_font(r_name, size_pt=NAME_FONT_PT, bold=True)

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(1.5)
    p_title.paragraph_format.line_spacing = 1.05
    r_title = p_title.add_run(header["target_title"].strip())
    _set_run_font(r_title, size_pt=BODY_FONT_PT, bold=True)

    contact_parts = [
        header.get("location", "").strip(),
        header.get("phone", "").strip(),
        header.get("email", "").strip(),
        header.get("linkedin", "").strip(),
        header.get("github", "").strip(),
        header.get("portfolio", "").strip(),
    ]
    contact_parts = [part for part in contact_parts if part]
    p_contact = doc.add_paragraph()
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(1)
    p_contact.paragraph_format.line_spacing = 1.05
    r_contact = p_contact.add_run(" | ".join(contact_parts))
    _set_run_font(r_contact, size_pt=BODY_FONT_PT)

    transport = (header.get("transport") or "").strip()
    last_header_p = p_contact
    if transport:
        p_transport = doc.add_paragraph()
        p_transport.paragraph_format.space_before = Pt(0)
        p_transport.paragraph_format.space_after = Pt(2)
        p_transport.paragraph_format.line_spacing = 1.05
        r_transport = p_transport.add_run(transport)
        _set_run_font(r_transport, size_pt=BODY_FONT_PT)
        last_header_p = p_transport

    if add_divider:
        last_header_p.paragraph_format.space_after = Pt(6)
        _add_bottom_border(last_header_p)


def _build_document(
    profile: dict[str, Any],
    include_photo: bool = False,
    page_size: str = "a4",
) -> Document:
    doc = Document()

    width_in, height_in = PAGE_SIZES_INCHES.get(page_size.lower(), PAGE_SIZES_INCHES["a4"])
    section = doc.sections[0]
    section.page_width = Inches(width_in)
    section.page_height = Inches(height_in)
    section.top_margin = Inches(MARGIN_INCHES)
    section.bottom_margin = Inches(MARGIN_INCHES)
    section.left_margin = Inches(MARGIN_INCHES)
    section.right_margin = Inches(MARGIN_INCHES)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = FONT_NAME
    normal_style.font.size = Pt(BODY_FONT_PT)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(2)
    normal_style.paragraph_format.line_spacing = 1.08

    render_cv_header(doc, profile["header"], include_photo=include_photo)

    # 1. SUMMARY
    _add_section_heading(doc, "SUMMARY")
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(0)
    p_sum.paragraph_format.space_after = Pt(2)
    p_sum.paragraph_format.line_spacing = 1.08
    r_sum = p_sum.add_run(profile["summary"].strip())
    _set_run_font(r_sum, size_pt=BODY_FONT_PT)

    # 2. EDUCATION (Degree only, no CGPA, no Matriculation)
    _add_section_heading(doc, "EDUCATION")
    for idx, edu in enumerate(profile.get("education", [])):
        p_deg = doc.add_paragraph()
        p_deg.paragraph_format.space_before = Pt(0 if idx == 0 else 3)
        p_deg.paragraph_format.space_after = Pt(0)
        p_deg.paragraph_format.line_spacing = 1.05
        p_deg.paragraph_format.keep_with_next = True
        r_deg = p_deg.add_run(edu["degree"].strip())
        _set_run_font(r_deg, size_pt=BODY_FONT_PT, bold=True)

        inst_parts = [edu["institution"].strip()]
        if edu.get("location"):
            inst_parts.append(edu["location"].strip())
        inst_line = f"{', '.join(inst_parts)} | {edu['graduation_date'].strip()}"
        p_inst = doc.add_paragraph()
        p_inst.paragraph_format.space_before = Pt(0)
        p_inst.paragraph_format.space_after = Pt(1.5)
        p_inst.paragraph_format.line_spacing = 1.05
        r_inst = p_inst.add_run(inst_line)
        _set_run_font(r_inst, size_pt=BODY_FONT_PT)

        coursework = edu.get("relevant_coursework") or []
        if coursework:
            p_cw = doc.add_paragraph()
            p_cw.paragraph_format.space_before = Pt(0)
            p_cw.paragraph_format.space_after = Pt(1.5)
            p_cw.paragraph_format.line_spacing = 1.05
            r_cw_lbl = p_cw.add_run("Relevant Coursework: ")
            _set_run_font(r_cw_lbl, size_pt=BODY_FONT_PT, bold=True)
            r_cw_val = p_cw.add_run(", ".join(c.strip() for c in coursework))
            _set_run_font(r_cw_val, size_pt=BODY_FONT_PT)

    # 3. TECHNICAL SKILLS (strict fixed order: Languages -> Backend -> APIs -> Database -> Data -> Tools -> Cloud)
    raw_skills = [
        (skill_category_rank(sg["category"]), idx, sg)
        for idx, sg in enumerate(profile.get("technical_skills", []))
        if [item for item in sg.get("items", []) if str(item).strip()]
    ]
    raw_skills.sort(key=lambda x: (x[0], x[1]))
    _add_section_heading(doc, "TECHNICAL SKILLS")
    for _, _, skill_group in raw_skills:
        items = [item.strip() for item in skill_group["items"] if str(item).strip()]
        p_sk = doc.add_paragraph()
        p_sk.paragraph_format.space_before = Pt(0)
        p_sk.paragraph_format.space_after = Pt(1.5)
        p_sk.paragraph_format.line_spacing = 1.06
        r_cat = p_sk.add_run(f"{skill_group['category'].strip()}: ")
        _set_run_font(r_cat, size_pt=BODY_FONT_PT, bold=True)
        r_items = p_sk.add_run(", ".join(items))
        _set_run_font(r_items, size_pt=BODY_FONT_PT)

    # 4. WORK EXPERIENCE
    _add_section_heading(doc, "WORK EXPERIENCE")
    for idx, role in enumerate(profile.get("work_experience", [])):
        p_role = doc.add_paragraph()
        p_role.paragraph_format.space_before = Pt(0 if idx == 0 else 4)
        p_role.paragraph_format.space_after = Pt(0)
        p_role.paragraph_format.line_spacing = 1.05
        p_role.paragraph_format.keep_with_next = True
        role_header = f"{role['title'].strip()} \u2014 {role['company'].strip()}, {role['location'].strip()}"
        r_role = p_role.add_run(role_header)
        _set_run_font(r_role, size_pt=BODY_FONT_PT, bold=True)

        p_date = doc.add_paragraph()
        p_date.paragraph_format.space_before = Pt(0)
        p_date.paragraph_format.space_after = Pt(1.5)
        p_date.paragraph_format.line_spacing = 1.05
        p_date.paragraph_format.keep_with_next = True
        date_text = format_date_range(
            start_date=role["start_date"],
            end_date=role["end_date"],
            employment_type=role["employment_type"],
            duration_months=role.get("duration_months"),
        )
        r_date = p_date.add_run(date_text)
        _set_run_font(r_date, size_pt=BODY_FONT_PT, italic=True)

        for bullet in role.get("bullets", []):
            p_b = doc.add_paragraph()
            p_b.paragraph_format.left_indent = Inches(0.18)
            p_b.paragraph_format.first_line_indent = Inches(-0.12)
            p_b.paragraph_format.space_before = Pt(0)
            p_b.paragraph_format.space_after = Pt(1.5)
            p_b.paragraph_format.line_spacing = 1.06
            r_b = p_b.add_run(f"\u2022 {bullet.strip()}")
            _set_run_font(r_b, size_pt=BODY_FONT_PT)

    # 5. PROJECTS (optional; rendered only if non-empty, with inline Tech: stack)
    projects = profile.get("projects") or []
    if projects:
        _add_section_heading(doc, "PROJECTS")
        for idx, proj in enumerate(projects):
            p_proj = doc.add_paragraph()
            p_proj.paragraph_format.space_before = Pt(0 if idx == 0 else 3.5)
            p_proj.paragraph_format.space_after = Pt(1.5)
            p_proj.paragraph_format.line_spacing = 1.05
            p_proj.paragraph_format.keep_with_next = True

            r_pname = p_proj.add_run(proj["name"].strip())
            _set_run_font(r_pname, size_pt=BODY_FONT_PT, bold=True)

            if proj.get("role"):
                r_prole = p_proj.add_run(f" \u2014 {proj['role'].strip()}")
                _set_run_font(r_prole, size_pt=BODY_FONT_PT)

            techs = get_project_technologies(proj)
            if techs:
                r_ptech = p_proj.add_run(f" | Tech: {', '.join(techs)}")
                _set_run_font(r_ptech, size_pt=BODY_FONT_PT, italic=True)

            if proj.get("url"):
                r_purl = p_proj.add_run(f" ({proj['url'].strip()})")
                _set_run_font(r_purl, size_pt=BODY_FONT_PT)

            for bullet in proj.get("bullets", []):
                p_pb = doc.add_paragraph()
                p_pb.paragraph_format.left_indent = Inches(0.18)
                p_pb.paragraph_format.first_line_indent = Inches(-0.12)
                p_pb.paragraph_format.space_before = Pt(0)
                p_pb.paragraph_format.space_after = Pt(1.5)
                p_pb.paragraph_format.line_spacing = 1.06
                r_pb = p_pb.add_run(f"\u2022 {bullet.strip()}")
                _set_run_font(r_pb, size_pt=BODY_FONT_PT)

    # 6. CERTIFICATIONS (rendered ONLY if non-empty)
    certs = profile.get("certifications") or []
    if certs:
        _add_section_heading(doc, "CERTIFICATIONS")
        for cert in certs:
            p_c = doc.add_paragraph()
            p_c.paragraph_format.space_before = Pt(0)
            p_c.paragraph_format.space_after = Pt(1.5)
            p_c.paragraph_format.line_spacing = 1.06
            parts = [cert["name"].strip()]
            if cert.get("issuer"):
                parts.append(cert["issuer"].strip())
            line = " \u2014 ".join(parts)
            if cert.get("date"):
                line = f"{line} ({cert['date'].strip()})"
            r_c = p_c.add_run(line)
            _set_run_font(r_c, size_pt=BODY_FONT_PT)

    # 7. REFERENCES (ONLY rendered when actual named referees are provided; omit empty / 'Available upon request')
    refs = profile.get("references")
    if not is_default_references_placeholder(refs) and isinstance(refs, list):
        _add_section_heading(doc, "REFERENCES")
        for ref in refs:
            p_ref = doc.add_paragraph()
            p_ref.paragraph_format.space_before = Pt(0)
            p_ref.paragraph_format.space_after = Pt(1.5)
            ref_line = (
                f"{ref['name'].strip()}, {ref['title'].strip()} at "
                f"{ref['company'].strip()} ({ref['contact'].strip()})"
            )
            r_ref = p_ref.add_run(ref_line)
            _set_run_font(r_ref, size_pt=BODY_FONT_PT)

    return doc


def compile_resume_docx(
    profile: dict[str, Any],
    output_path: Path,
    include_photo: bool = False,
    page_size: str = "a4",
    auto_fit_one_page: bool = True,
) -> dict[str, Any]:
    """Compile profile to a 1-page ATS .docx and return layout metrics."""
    working = copy.deepcopy(profile)
    trimmed_bullets = 0
    trimmed_projects = 0

    while True:
        doc = _build_document(
            working,
            include_photo=include_photo,
            page_size=page_size,
        )
        est_h, max_h = estimate_docx_height_pt(doc)
        if not auto_fit_one_page or est_h <= max_h:
            break

        bullet_holders = [
            item
            for item in (working.get("work_experience", []) + working.get("projects", []))
            if len(item.get("bullets", [])) > 1
        ]
        if bullet_holders:
            bullet_holders.sort(key=lambda r: len(r["bullets"]), reverse=True)
            bullet_holders[0]["bullets"].pop()
            trimmed_bullets += 1
            continue

        if working.get("projects"):
            working["projects"].pop()
            trimmed_projects += 1
            continue

        break

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return {
        "output_path": str(output_path),
        "estimated_height_pt": est_h,
        "printable_height_pt": max_h,
        "page_fill_pct": round((est_h / max_h) * 100.0, 1) if max_h else 0.0,
        "trimmed_bullets": trimmed_bullets,
        "trimmed_projects": trimmed_projects,
        "include_photo": include_photo,
        "page_size": page_size,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Compile resume JSON to 1-page ATS .docx.")
    parser.add_argument("--profile", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--include-photo", action="store_true")
    parser.add_argument("--page-size", choices=["a4", "letter"], default="a4")
    args = parser.parse_args(argv)

    profile = json.loads(args.profile.read_text(encoding="utf-8"))
    metrics = compile_resume_docx(
        profile=profile,
        output_path=args.out,
        include_photo=args.include_photo,
        page_size=args.page_size,
    )
    print(json.dumps(metrics, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
