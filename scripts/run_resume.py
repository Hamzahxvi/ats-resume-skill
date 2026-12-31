"""Single-command runner: validate -> match_jd -> compile (CV + Cover Letter + Email) -> qa."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

# Ensure repo root is on sys.path when executed as `python scripts/run_resume.py`
REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from scripts.compile_cover_letter import compile_cover_letter_docx
from scripts.compile_resume_docx import compile_resume_docx
from scripts.generate_application_email import generate_application_email_txt
from scripts.match_jd import (
    extract_jd_company,
    extract_jd_location,
    extract_jd_role,
    tailor_profile_to_jd,
)
from scripts.qa_resume import (
    qa_application_email_txt,
    qa_cover_letter_docx,
    qa_resume_docx,
)
from scripts.rules import (
    build_application_email_filename,
    build_cover_letter_filename,
    build_default_cv_filename,
    build_job_folder_name,
)
from scripts.validate_profile import DEFAULT_SCHEMA_PATH, validate_profile


def resolve_output_paths(
    profile: dict[str, Any],
    output_path: Path | None = None,
    jd_text: str | None = None,
    output_dir: Path | None = None,
) -> dict[str, Path]:
    """Resolve output paths for CV, Cover Letter, and Application Email.

    When neither --out nor --out-dir is overridden, creates `output/<Role_Specific>/`
    and emits all three files inside it.
    """
    header = profile.get("header", {})
    name = header.get("name", "Candidate")
    role = header.get("target_title") or (extract_jd_role(jd_text) if jd_text else None) or "Resume"

    if output_path is not None:
        job_dir = output_path.parent
        cv_path = output_path
    elif output_dir is not None:
        job_dir = output_dir / build_job_folder_name(role)
        cv_path = job_dir / build_default_cv_filename(name=name, role=role)
    else:
        job_dir = REPO_ROOT / "output" / build_job_folder_name(role)
        cv_path = job_dir / build_default_cv_filename(name=name, role=role)

    return {
        "job_dir": job_dir,
        "cv": cv_path,
        "cover_letter": job_dir / build_cover_letter_filename(name=name, role=role),
        "application_email": job_dir / build_application_email_filename(name=name, role=role),
    }


def resolve_output_path(
    profile: dict[str, Any],
    output_path: Path | None = None,
    jd_text: str | None = None,
    output_dir: Path | None = None,
) -> Path:
    """Resolve the CV .docx output path."""
    return resolve_output_paths(
        profile=profile,
        output_path=output_path,
        jd_text=jd_text,
        output_dir=output_dir,
    )["cv"]


def run_pipeline(
    profile_path: Path,
    output_path: Path | None = None,
    jd_path: Path | None = None,
    schema_path: Path = DEFAULT_SCHEMA_PATH,
    include_photo: bool = False,
    page_size: str = "a4",
    report_path: Path | None = None,
    output_dir: Path | None = None,
    job_source: str | None = None,
    job_posted_date: str | None = None,
    cover_letter_lang: str = "en",
) -> dict[str, Any]:
    """Execute the full ATS 1-page application bundle pipeline and return a structured report."""
    profile = json.loads(profile_path.read_text(encoding="utf-8"))
    jd_text = jd_path.read_text(encoding="utf-8") if jd_path is not None else None

    # Step 1: Validate
    is_valid, val_errors = validate_profile(profile, schema_path=schema_path)
    if not is_valid:
        report = {
            "status": "failed_validation",
            "validation": {"passed": False, "errors": val_errors},
            "jd_match": None,
            "compile": None,
            "cover_letter": None,
            "application_email": None,
            "qa": None,
            "qa_cover_letter": None,
            "qa_application_email": None,
        }
        if report_path:
            report_path.parent.mkdir(parents=True, exist_ok=True)
            report_path.write_text(json.dumps(report, indent=2), encoding="utf-8")
        return report

    # Step 2: JD-driven tailoring (optional)
    jd_report = None
    active_profile = profile
    if jd_text is not None:
        active_profile, jd_report = tailor_profile_to_jd(profile, jd_text)

    header = active_profile.get("header", {})
    target_name = header.get("name", "Candidate")
    target_role = header.get("target_title") or (extract_jd_role(jd_text) if jd_text else None) or "Resume"
    target_company = extract_jd_company(jd_text) if jd_text else None
    target_location = extract_jd_location(jd_text) if jd_text else None

    # Step 3: Resolve per-job output folder and compile CV + Cover Letter + Application Email
    paths = resolve_output_paths(
        profile=active_profile,
        output_path=output_path,
        jd_text=jd_text,
        output_dir=output_dir,
    )
    compile_metrics = compile_resume_docx(
        profile=active_profile,
        output_path=paths["cv"],
        include_photo=include_photo,
        page_size=page_size,
    )
    cover_letter_metrics = compile_cover_letter_docx(
        profile=active_profile,
        output_path=paths["cover_letter"],
        target_role=target_role,
        target_company=target_company,
        target_location=target_location,
        job_source=job_source,
        job_posted_date=job_posted_date,
        language=cover_letter_lang,
        jd_report=jd_report,
        page_size=page_size,
    )
    email_metrics = generate_application_email_txt(
        profile=active_profile,
        output_path=paths["application_email"],
        target_role=target_role,
        target_company=target_company,
        jd_report=jd_report,
    )

    # Step 4: QA gates across all 3 deliverables
    qa_cv = qa_resume_docx(paths["cv"], allow_photo=include_photo)
    qa_cl = qa_cover_letter_docx(
        paths["cover_letter"],
        expected_role=target_role,
        expected_company=target_company,
        expected_job_source=job_source or active_profile.get("job_source"),
    )
    qa_email = qa_application_email_txt(
        paths["application_email"],
        expected_role=target_role,
        expected_name=target_name,
    )

    all_passed = qa_cv["passed"] and qa_cl["passed"] and qa_email["passed"]
    total_violations = (
        qa_cv["violation_count"] + qa_cl["violation_count"] + qa_email["violation_count"]
    )

    report = {
        "status": "passed" if all_passed else "failed_qa",
        "job_dir": str(paths["job_dir"]),
        "validation": {"passed": True, "errors": []},
        "jd_match": jd_report,
        "compile": compile_metrics,
        "cover_letter": cover_letter_metrics,
        "application_email": email_metrics,
        "qa": qa_cv,
        "qa_cover_letter": qa_cl,
        "qa_application_email": qa_email,
        "total_violations": total_violations,
    }
    if report_path:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, indent=2), encoding="utf-8")
    return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build and QA-verify a 1-page ATS CV, Cover Letter, and Application Email."
    )
    parser.add_argument(
        "--profile",
        type=Path,
        default=REPO_ROOT / "data" / "sample_profile.json",
        help="Path to candidate profile JSON (default: data/sample_profile.json)",
    )
    parser.add_argument(
        "--jd",
        type=Path,
        default=None,
        help="Optional path to target Job Description (.txt) for keyword tailoring",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=None,
        help="Optional explicit CV .docx path (default: output/<Role_Specific>/<Name>_<Role Specific>_CV.docx)",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=None,
        help="Optional base output directory (creates <out-dir>/<Role_Specific>/)",
    )
    parser.add_argument(
        "--include-photo",
        action="store_true",
        help="Opt-in flag to include header.photo_path on CV (disabled by default for ATS)",
    )
    parser.add_argument(
        "--page-size",
        choices=["a4", "letter"],
        default="a4",
        help="Page size for 1-page layout (default: a4)",
    )
    parser.add_argument(
        "--report",
        type=Path,
        default=None,
        help="Optional path to write full JSON pipeline report",
    )
    parser.add_argument(
        "--job-source",
        type=str,
        default=None,
        help="Where the job was advertised (e.g., LinkedIn, JobStreet, MYFutureJobs, company website)",
    )
    parser.add_argument(
        "--job-posted-date",
        type=str,
        default=None,
        help="Optional job advertisement date (e.g., '15 December 2026')",
    )
    parser.add_argument(
        "--cover-letter-lang",
        choices=["en", "bm"],
        default="en",
        help="Cover letter language: 'en' (English, default) or 'bm' (Bahasa Melayu)",
    )
    args = parser.parse_args(argv)

    report = run_pipeline(
        profile_path=args.profile,
        output_path=args.out,
        jd_path=args.jd,
        include_photo=args.include_photo,
        page_size=args.page_size,
        report_path=args.report,
        output_dir=args.out_dir,
        job_source=args.job_source,
        job_posted_date=args.job_posted_date,
        cover_letter_lang=args.cover_letter_lang,
    )

    if report["status"] == "failed_validation":
        print("VALIDATION FAILED:")
        for err in report["validation"]["errors"]:
            print(f"  - {err}")
        return 1

    if report["jd_match"]:
        jm = report["jd_match"]
        print(
            f"JD Match: {jm['match_score_pct']}% "
            f"({jm['matched_count']}/{jm['jd_keyword_count']} keywords matched)"
        )
        if jm["missing_keywords"]:
            print(f"  Missing JD keywords: {', '.join(jm['missing_keywords'][:10])}")

    cm = report["compile"]
    cl = report["cover_letter"]
    em = report["application_email"]
    print(f"Job Folder:        {report['job_dir']}")
    print(
        f"CV:                {cm['output_path']} "
        f"(Page fill: {cm['page_fill_pct']}%, trimmed bullets: {cm['trimmed_bullets']})"
    )
    print(
        f"Cover Letter:      {cl['output_path']} "
        f"(Page fill: {cl['page_fill_pct']}%)"
    )
    print(f"Application Email: {em['output_path']} ({em['body_line_count']} lines)")

    if report["status"] == "passed":
        print("QA PASSED: 0 violations across CV, Cover Letter, and Application Email.")
        return 0

    print(f"QA FAILED: {report['total_violations']} total violation(s):")
    for label, qa_block in (
        ("CV", report["qa"]),
        ("Cover Letter", report["qa_cover_letter"]),
        ("Application Email", report["qa_application_email"]),
    ):
        for v in qa_block["violations"]:
            detail = f" [{v['detail']}]" if v.get("detail") else ""
            print(f"  - [{label}] ({v['code']}) {v['message']}{detail}")
    return 1


if __name__ == "__main__":
    sys.exit(main())
