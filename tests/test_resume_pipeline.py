"""Unit and integration tests for the ATS 1-page fresh-grad application bundle pipeline."""

from __future__ import annotations

import copy
import json
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from scripts.compile_cover_letter import (
    compile_cover_letter_docx,
    normalize_bullet_to_gerund_phrase,
)
from scripts.compile_resume_docx import compile_resume_docx
from scripts.generate_application_email import generate_application_email_txt
from scripts.match_jd import extract_jd_keywords, tailor_profile_to_jd
from scripts.qa_resume import (
    qa_application_email_txt,
    qa_cover_letter_docx,
    qa_resume_docx,
)
from scripts.rules import (
    ANTI_OVERCLAIM_PHRASES,
    TECHNICAL_SKILLS_CATEGORY_ORDER,
    build_application_email_filename,
    build_cover_letter_filename,
    build_default_cv_filename,
    build_job_folder_name,
    format_date_range,
)
from scripts.run_resume import resolve_output_paths, run_pipeline
from scripts.validate_profile import validate_profile

REPO_ROOT = Path(__file__).resolve().parent.parent
SAMPLE_PROFILE_PATH = REPO_ROOT / "data" / "sample_profile.json"
SAMPLE_JD_PATH = REPO_ROOT / "data" / "sample_jd.txt"


@pytest.fixture
def sample_profile() -> dict:
    return json.loads(SAMPLE_PROFILE_PATH.read_text(encoding="utf-8"))


@pytest.fixture
def sample_jd() -> str:
    return SAMPLE_JD_PATH.read_text(encoding="utf-8")


def test_job_folder_and_all_three_deliverables_created(
    sample_profile: dict, tmp_path: Path
) -> None:
    assert build_job_folder_name("Junior Backend Engineer") == "Junior_Backend_Engineer"
    assert (
        build_default_cv_filename("Amirul Hakim", "Junior Backend Engineer")
        == "Amirul_Hakim_Junior_Backend_Engineer_CV.docx"
    )
    assert (
        build_cover_letter_filename("Amirul Hakim", "Junior Backend Engineer")
        == "Amirul_Hakim_Junior_Backend_Engineer_Cover_Letter.docx"
    )
    assert (
        build_application_email_filename("Amirul Hakim", "Junior Backend Engineer")
        == "Amirul_Hakim_Junior_Backend_Engineer_Application_Email.txt"
    )
    # Sanitizes invalid filesystem characters cleanly
    assert (
        build_default_cv_filename("Aina/Nur:Binti*", "Data & Cloud/API Engineer?")
        == "Aina_Nur_Binti_Data_Cloud_API_Engineer_CV.docx"
    )

    paths = resolve_output_paths(sample_profile, output_path=None, output_dir=tmp_path)
    expected_dir = tmp_path / "Junior_Backend_Engineer"
    assert paths["job_dir"] == expected_dir
    assert paths["cv"] == expected_dir / "Amirul_Hakim_bin_Azman_Junior_Backend_Engineer_CV.docx"
    assert (
        paths["cover_letter"]
        == expected_dir / "Amirul_Hakim_bin_Azman_Junior_Backend_Engineer_Cover_Letter.docx"
    )
    assert (
        paths["application_email"]
        == expected_dir / "Amirul_Hakim_bin_Azman_Junior_Backend_Engineer_Application_Email.txt"
    )

    report = run_pipeline(
        profile_path=SAMPLE_PROFILE_PATH,
        jd_path=SAMPLE_JD_PATH,
        output_path=None,
        output_dir=tmp_path,
    )
    assert report["status"] == "passed"
    assert report["total_violations"] == 0
    assert Path(report["job_dir"]) == expected_dir
    assert Path(report["compile"]["output_path"]).is_file()
    assert Path(report["cover_letter"]["output_path"]).is_file()
    assert Path(report["application_email"]["output_path"]).is_file()


def test_technical_skills_appears_immediately_before_work_experience(
    tmp_path: Path,
) -> None:
    report = run_pipeline(
        profile_path=SAMPLE_PROFILE_PATH,
        jd_path=SAMPLE_JD_PATH,
        output_dir=tmp_path,
    )
    assert report["status"] == "passed"
    sections = report["qa"]["metrics"]["sections_found"]
    assert sections == [
        "SUMMARY",
        "EDUCATION",
        "TECHNICAL SKILLS",
        "WORK EXPERIENCE",
        "PROJECTS",
        "CERTIFICATIONS",
    ]
    assert sections.index("TECHNICAL SKILLS") + 1 == sections.index("WORK EXPERIENCE")
    assert report["qa"]["metrics"]["skill_categories_found"] == TECHNICAL_SKILLS_CATEGORY_ORDER

    # Swap TECHNICAL SKILLS and WORK EXPERIENCE headings in the .docx -> QA must fail
    cv_path = Path(report["compile"]["output_path"])
    doc = Document(str(cv_path))
    for p in doc.paragraphs:
        if p.text.strip() == "TECHNICAL SKILLS":
            p.runs[0].text = "WORK EXPERIENCE"
        elif p.text.strip() == "WORK EXPERIENCE":
            p.runs[0].text = "TECHNICAL SKILLS"
    doc.save(str(cv_path))

    qa_bad = qa_resume_docx(cv_path)
    assert qa_bad["passed"] is False
    codes = {v["code"] for v in qa_bad["violations"]}
    assert "skills_not_before_work_experience" in codes
    assert "section_order_mismatch" in codes


def test_cover_letter_and_application_email_qa_and_linters(
    sample_profile: dict, tmp_path: Path
) -> None:
    cl_path = tmp_path / "cover_letter.docx"
    email_path = tmp_path / "application_email.txt"

    compile_cover_letter_docx(
        profile=sample_profile,
        output_path=cl_path,
        target_role="Junior Backend Engineer",
        target_company="NusaTech Logistics",
        target_location="Kuala Lumpur / Selangor",
        job_source="JobStreet",
        job_posted_date="15 December 2026",
    )
    generate_application_email_txt(
        profile=sample_profile,
        output_path=email_path,
        target_role="Junior Backend Engineer",
        target_company="NusaTech Logistics",
    )

    qa_cl = qa_cover_letter_docx(
        cl_path,
        expected_role="Junior Backend Engineer",
        expected_company="NusaTech Logistics",
        expected_job_source="JobStreet",
    )
    assert qa_cl["passed"] is True
    assert qa_cl["violation_count"] == 0
    assert qa_cl["metrics"]["numbered_paragraphs"] == ["2", "3", "4", "5", "6"]

    cl_doc = Document(str(cl_path))
    cl_text = "\n".join(p.text for p in cl_doc.paragraphs)
    assert "Date:" in cl_text
    assert "Tel: +60 12-345 6789    Email: amirul.hakim.sample@example.com" in cl_text
    assert "Human Resources Department," in cl_text
    assert "Dear Sir/Madam," in cl_text
    assert "APPLICATION FOR JUNIOR BACKEND ENGINEER" in cl_text
    assert "I respectfully refer to the matter above." in cl_text
    assert "2.    For your information, my name is Amirul Hakim bin Azman" in cl_text
    assert "as advertised on JobStreet on 15 December 2026." in cl_text
    assert "4.    Enclosed is my CV for your review." in cl_text
    assert "Own Transport (Car, Licence D)" in cl_text
    assert "6.    I hope my application receives your favorable consideration" in cl_text
    assert "Yours sincerely," in cl_text

    # Bahasa Melayu formal letter also passes QA
    cl_bm_path = tmp_path / "cover_letter_bm.docx"
    compile_cover_letter_docx(
        profile=sample_profile,
        output_path=cl_bm_path,
        target_role="Jurutera Perisian Junior",
        target_company="NusaTech Logistics",
        job_source="MYFutureJobs",
        language="bm",
    )
    qa_bm = qa_cover_letter_docx(
        cl_bm_path,
        expected_role="Jurutera Perisian Junior",
        expected_company="NusaTech Logistics",
        expected_job_source="MYFutureJobs",
    )
    assert qa_bm["passed"] is True
    bm_text = "\n".join(p.text for p in Document(str(cl_bm_path)).paragraphs)
    assert "Perkara di atas adalah dengan segala hormatnya dirujuk." in bm_text
    assert "PERMOHONAN JAWATAN SEBAGAI JURUTERA PERISIAN JUNIOR" in bm_text

    qa_em = qa_application_email_txt(
        email_path,
        expected_role="Junior Backend Engineer",
        expected_name="Amirul Hakim bin Azman",
    )
    assert qa_em["passed"] is True
    assert qa_em["violation_count"] == 0

    email_text = email_path.read_text(encoding="utf-8")
    assert email_text.startswith("Subject: Application for Junior Backend Engineer \u2013 Amirul Hakim bin Azman")
    assert "Own Transport (Car, Licence D)" in email_text

    # Inject forbidden term, overclaim phrase, and wrong font into cover letter -> QA must fail
    bad_cl_doc = Document(str(cl_path))
    p = bad_cl_doc.add_paragraph()
    r = p.add_run("I graduated with CGPA 3.90 and spearheaded world-class services.")
    r.font.name = "Arial"
    r.font.size = Pt(9.5)
    bad_cl_doc.save(str(cl_path))

    qa_cl_bad = qa_cover_letter_docx(cl_path, expected_role="Junior Backend Engineer")
    assert qa_cl_bad["passed"] is False
    cl_codes = {v["code"] for v in qa_cl_bad["violations"]}
    assert "forbidden_cgpa_gpa_pngk" in cl_codes
    assert "anti_overclaim" in cl_codes
    assert "font_family_mismatch" in cl_codes
    assert "font_size_mismatch" in cl_codes

    # Inject forbidden term & overclaim phrase into application email -> QA must fail
    email_path.write_text(
        email_text + "\nAwarded JPA scholarship and delivered cutting-edge tools.\n",
        encoding="utf-8",
    )
    qa_em_bad = qa_application_email_txt(
        email_path,
        expected_role="Junior Backend Engineer",
        expected_name="Amirul Hakim bin Azman",
    )
    assert qa_em_bad["passed"] is False
    em_codes = {v["code"] for v in qa_em_bad["violations"]}
    assert "forbidden_scholarship" in em_codes
    assert "anti_overclaim" in em_codes


def test_projects_render_with_technical_skills_and_stay_one_page(
    sample_profile: dict, sample_jd: str, tmp_path: Path
) -> None:
    profile = copy.deepcopy(sample_profile)
    profile["projects"] = [
        {
            "name": "Campus Event Flyer Tool",
            "tech_stack": ["HTML", "CSS"],
            "bullets": ["Built a static flyer generator for student club posters."],
        },
        {
            "name": "Warehouse Billing & Dispatch API",
            "role": "Final Year Project",
            "technologies": ["Docker", "Python", "FastAPI", "PostgreSQL", "pytest"],
            "bullets": [
                "Built FastAPI REST APIs with PostgreSQL reporting queries and pytest CI checks.",
                "Added CSV/JSON invoice import validation and Docker Compose local setup.",
            ],
        },
    ]

    is_valid, errors = validate_profile(profile)
    assert is_valid is True, errors

    tailored, jd_report = tailor_profile_to_jd(profile, sample_jd, max_projects=2)
    assert tailored["projects"][0]["name"] == "Warehouse Billing & Dispatch API"
    assert jd_report["project_ranking"][0]["project"] == "Warehouse Billing & Dispatch API"

    docx_path = tmp_path / "projects_test.docx"
    compile_resume_docx(tailored, docx_path, auto_fit_one_page=True)
    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is True
    assert "PROJECTS" in qa["metrics"]["sections_found"]

    doc = Document(str(docx_path))
    project_lines = [p.text for p in doc.paragraphs if "Warehouse Billing & Dispatch API" in p.text]
    assert project_lines
    assert "Tech:" in project_lines[0]
    assert "Python" in project_lines[0]
    assert "FastAPI" in project_lines[0]


def test_technical_skills_follow_exact_category_order_and_qa_catches_misorder(
    sample_profile: dict, sample_jd: str, tmp_path: Path
) -> None:
    shuffled = copy.deepcopy(sample_profile)
    shuffled["technical_skills"] = [
        {"category": "Cloud", "items": ["AWS"]},
        {"category": "Tools", "items": ["Jira", "Git", "Docker", "pytest"]},
        {"category": "Data", "items": []},
        {"category": "Database", "items": ["SQLite", "PostgreSQL"]},
        {"category": "APIs", "items": ["Postman", "REST APIs"]},
        {"category": "Backends", "items": ["Flask", "FastAPI"]},
        {"category": "Languages", "items": ["Bash", "Python", "SQL"]},
    ]

    tailored, _ = tailor_profile_to_jd(shuffled, sample_jd)
    cats = [c["category"] for c in tailored["technical_skills"]]
    assert cats == ["Languages", "Backends", "APIs", "Database", "Tools", "Cloud"]
    lang_items = tailored["technical_skills"][0]["items"]
    assert lang_items.index("Python") < lang_items.index("Bash")

    docx_path = tmp_path / "ordered_skills.docx"
    compile_resume_docx(tailored, docx_path)
    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is True
    assert qa["metrics"]["skill_categories_found"] == [
        "Languages",
        "Backends",
        "APIs",
        "Database",
        "Tools",
        "Cloud",
    ]

    doc = Document(str(docx_path))
    skill_paras = [p for p in doc.paragraphs if p.text.startswith(("Languages:", "Cloud:"))]
    assert len(skill_paras) == 2
    skill_paras[0].runs[0].text, skill_paras[1].runs[0].text = (
        skill_paras[1].runs[0].text,
        skill_paras[0].runs[0].text,
    )
    doc.save(str(docx_path))

    qa_bad = qa_resume_docx(docx_path)
    assert qa_bad["passed"] is False
    assert "skills_category_order_mismatch" in {v["code"] for v in qa_bad["violations"]}


def test_references_omitted_when_available_upon_request_and_rendered_for_named_referees(
    sample_profile: dict, tmp_path: Path
) -> None:
    p_default = copy.deepcopy(sample_profile)
    p_default["references"] = "Available upon request"
    out_default = tmp_path / "no_refs.docx"
    compile_resume_docx(p_default, out_default)
    qa_default = qa_resume_docx(out_default)
    assert qa_default["passed"] is True
    assert "REFERENCES" not in qa_default["metrics"]["sections_found"]
    doc = Document(str(out_default))
    assert all("Available upon request" not in p.text for p in doc.paragraphs)

    p_h = doc.add_paragraph()
    r_h = p_h.add_run("REFERENCES")
    r_h.font.name = "Arial"
    r_h.font.size = Pt(10.5)
    r_h.bold = True
    p_b = doc.add_paragraph()
    r_b = p_b.add_run("Available upon request")
    r_b.font.name = "Arial"
    r_b.font.size = Pt(9.5)
    doc.save(str(out_default))

    qa_injected = qa_resume_docx(out_default)
    assert qa_injected["passed"] is False
    assert "default_references_not_omitted" in {v["code"] for v in qa_injected["violations"]}

    p_named = copy.deepcopy(sample_profile)
    p_named["references"] = [
        {
            "name": "Farid Razak",
            "title": "Engineering Manager",
            "company": "NusaTech Solutions Sdn. Bhd.",
            "contact": "farid.sample@example.com",
        }
    ]
    out_named = tmp_path / "named_refs.docx"
    compile_resume_docx(p_named, out_named)
    qa_named = qa_resume_docx(out_named)
    assert qa_named["passed"] is True
    assert "REFERENCES" in qa_named["metrics"]["sections_found"]
    doc_named = Document(str(out_named))
    assert any("Farid Razak" in p.text for p in doc_named.paragraphs)


def test_one_page_constraint_auto_fits_and_qa_catches_overflow(
    sample_profile: dict, tmp_path: Path
) -> None:
    bloated = copy.deepcopy(sample_profile)
    bloated["work_experience"][0]["bullets"] = [
        f"Built and maintained Python FastAPI service module {i} with PostgreSQL queries and pytest coverage for internal operations reporting."
        for i in range(1, 20)
    ]
    fitted_docx = tmp_path / "fitted.docx"
    metrics = compile_resume_docx(bloated, fitted_docx, auto_fit_one_page=True)
    assert metrics["trimmed_bullets"] > 0
    qa_fitted = qa_resume_docx(fitted_docx)
    assert qa_fitted["passed"] is True

    overflow_docx = tmp_path / "overflow.docx"
    compile_resume_docx(bloated, overflow_docx, auto_fit_one_page=False)
    qa_overflow = qa_resume_docx(overflow_docx)
    assert qa_overflow["passed"] is False
    assert "exceeds_one_page" in {v["code"] for v in qa_overflow["violations"]}


def test_one_page_qa_catches_explicit_page_break(
    sample_profile: dict, tmp_path: Path
) -> None:
    docx_path = tmp_path / "page_break.docx"
    compile_resume_docx(sample_profile, docx_path)

    doc = Document(str(docx_path))
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._r.append(br)
    doc.save(str(docx_path))

    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is False
    assert "exceeds_one_page" in {v["code"] for v in qa["violations"]}


@pytest.mark.parametrize(
    "forbidden_text,expected_qa_code",
    [
        ("Graduated with CGPA 3.85 in Computer Science.", "forbidden_cgpa_gpa_pngk"),
        ("Maintained a strong GPA of 3.9 during degree.", "forbidden_cgpa_gpa_pngk"),
        ("Achieved PNGK 3.80 in final semester.", "forbidden_cgpa_gpa_pngk"),
        ("Awarded JPA Scholarship for undergraduate studies.", "forbidden_scholarship"),
        ("Penerima Biasiswa Yayasan Negeri.", "forbidden_scholarship"),
        ("Completed foundation at Kolej Matrikulasi Selangor.", "forbidden_pre_university"),
        ("Finished Science Matriculation Programme in 2022.", "forbidden_pre_university"),
        ("Obtained 9A in SPM examinations.", "forbidden_pre_university"),
    ],
)
def test_forbidden_terms_rejected_in_schema_and_qa(
    sample_profile: dict,
    tmp_path: Path,
    forbidden_text: str,
    expected_qa_code: str,
) -> None:
    bad_profile = copy.deepcopy(sample_profile)
    bad_profile["work_experience"][0]["bullets"][0] = forbidden_text

    is_valid, errors = validate_profile(bad_profile)
    assert is_valid is False
    assert errors

    docx_path = tmp_path / f"{expected_qa_code}.docx"
    compile_resume_docx(bad_profile, docx_path)
    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is False
    assert expected_qa_code in {v["code"] for v in qa["violations"]}


def test_short_tenure_bracket_auto_format_and_qa_enforcement(
    sample_profile: dict, tmp_path: Path
) -> None:
    assert (
        format_date_range("2026-09", "2027-01", "Internship", duration_months=4)
        == "September 2026 \u2013 January 2027 (Internship for 4 months)"
    )
    assert (
        format_date_range("2021-06", "2021-08", "Contract", duration_months=3)
        == "June 2021 \u2013 August 2021 (Contract for 3 months)"
    )
    assert (
        format_date_range("2024-01", "2025-10", "Full-Time")
        == "January 2024 \u2013 October 2025"
    )

    docx_path = tmp_path / "missing_bracket.docx"
    compile_resume_docx(sample_profile, docx_path)
    doc = Document(str(docx_path))
    replaced = False
    for p in doc.paragraphs:
        if "(Internship for 4 months)" in p.text:
            for r in p.runs:
                r.text = r.text.replace(" (Internship for 4 months)", "")
            replaced = True
    assert replaced is True
    doc.save(str(docx_path))

    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is False
    assert "missing_short_tenure_label" in {v["code"] for v in qa["violations"]}


@pytest.mark.parametrize("phrase", ANTI_OVERCLAIM_PHRASES)
def test_anti_overclaim_linter_flags_all_banned_phrases(
    sample_profile: dict, tmp_path: Path, phrase: str
) -> None:
    hype_profile = copy.deepcopy(sample_profile)
    hype_profile["work_experience"][0]["bullets"][0] = (
        f"Delivered {phrase} backend features using Python and SQL."
    )
    docx_path = tmp_path / f"hype_{phrase.replace(' ', '_')}.docx"
    compile_resume_docx(hype_profile, docx_path)

    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is False
    assert "anti_overclaim" in {v["code"] for v in qa["violations"]}


def test_jd_keyword_matching_prioritizes_relevant_bullets(
    sample_profile: dict, sample_jd: str
) -> None:
    profile = copy.deepcopy(sample_profile)
    profile["work_experience"][0]["bullets"] = [
        "Organized office stationery cupboard and printed visitor badges.",
        "Updated team wiki meeting notes every Friday.",
        "Built FastAPI REST APIs in Python with PostgreSQL indexing, Docker, and pytest in GitHub Actions.",
        "Created PowerPoint slides for quarterly townhall.",
        "Assisted with desk seating arrangements.",
    ]

    keywords = extract_jd_keywords(sample_jd)
    assert "python" in keywords
    assert "postgresql" in keywords
    assert "fastapi" in keywords

    tailored, report = tailor_profile_to_jd(profile, sample_jd, max_bullets_per_role=3)
    kept_bullets = tailored["work_experience"][0]["bullets"]
    assert len(kept_bullets) == 3
    assert "FastAPI REST APIs" in kept_bullets[0]
    assert report["match_score_pct"] > 50.0
    assert "python" in report["matched_keywords"]
    assert "postgresql" in report["matched_keywords"]


def test_certifications_omitted_when_empty(
    sample_profile: dict, tmp_path: Path
) -> None:
    minimal = copy.deepcopy(sample_profile)
    minimal["certifications"] = []
    minimal.pop("references", None)

    docx_path = tmp_path / "no_certs.docx"
    compile_resume_docx(minimal, docx_path)
    qa = qa_resume_docx(docx_path)
    assert qa["passed"] is True
    assert "CERTIFICATIONS" not in qa["metrics"]["sections_found"]
    assert "REFERENCES" not in qa["metrics"]["sections_found"]


def test_cover_letter_gerund_normalization_and_no_stacked_parentheticals(
    sample_profile: dict, tmp_path: Path
) -> None:
    assert (
        normalize_bullet_to_gerund_phrase("Added automated pytest integration tests.")
        == "adding automated pytest integration tests"
    )
    assert (
        normalize_bullet_to_gerund_phrase("Built and maintained 6 FastAPI endpoints in Python.")
        == "building and maintaining 6 FastAPI endpoints in Python"
    )
    assert (
        normalize_bullet_to_gerund_phrase("Optimized PostgreSQL reporting queries.")
        == "optimizing PostgreSQL reporting queries"
    )

    cl_path = tmp_path / "polished_cl.docx"
    compile_cover_letter_docx(
        profile=sample_profile,
        output_path=cl_path,
        target_role="Junior Backend Engineer",
        job_source="LinkedIn",
    )
    qa = qa_cover_letter_docx(
        cl_path,
        expected_role="Junior Backend Engineer",
        expected_job_source="LinkedIn",
    )
    assert qa["passed"] is True

    text = "\n".join(p.text for p in Document(str(cl_path)).paragraphs)
    assert ") (" not in text
    assert "in added " not in text.lower()
    assert "in built " not in text.lower()
    assert "in wrote " not in text.lower()


def test_canonical_rerun_overwrites_without_numeric_suffixes(tmp_path: Path) -> None:
    r1 = run_pipeline(
        profile_path=SAMPLE_PROFILE_PATH,
        jd_path=SAMPLE_JD_PATH,
        output_dir=tmp_path,
    )
    r2 = run_pipeline(
        profile_path=SAMPLE_PROFILE_PATH,
        jd_path=SAMPLE_JD_PATH,
        output_dir=tmp_path,
    )
    assert r1["status"] == "passed"
    assert r2["status"] == "passed"
    assert r1["compile"]["output_path"] == r2["compile"]["output_path"]

    job_dir = Path(r2["job_dir"])
    files = sorted(p.name for p in job_dir.iterdir())
    assert files == [
        "Amirul_Hakim_bin_Azman_Junior_Backend_Engineer_Application_Email.txt",
        "Amirul_Hakim_bin_Azman_Junior_Backend_Engineer_CV.docx",
        "Amirul_Hakim_bin_Azman_Junior_Backend_Engineer_Cover_Letter.docx",
    ]


def test_tracked_example_bin_contoh_output_exists_and_passes_qa() -> None:
    example_dir = REPO_ROOT / "examples" / "output" / "Junior_Backend_Engineer"
    cv_path = example_dir / "example_bin_contoh_Junior_Backend_Engineer_CV.docx"
    cl_path = example_dir / "example_bin_contoh_Junior_Backend_Engineer_Cover_Letter.docx"
    email_path = example_dir / "example_bin_contoh_Junior_Backend_Engineer_Application_Email.txt"

    assert cv_path.is_file()
    assert cl_path.is_file()
    assert email_path.is_file()

    assert qa_resume_docx(cv_path)["passed"] is True
    assert (
        qa_cover_letter_docx(
            cl_path,
            expected_role="Junior Backend Engineer",
            expected_job_source="JobStreet",
        )["passed"]
        is True
    )
    assert (
        qa_application_email_txt(
            email_path,
            expected_role="Junior Backend Engineer",
            expected_name="example bin contoh",
        )["passed"]
        is True
    )
