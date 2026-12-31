"""Generate a concise, copy-paste-ready Application Email (.txt) tailored to the target JD."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from scripts.compile_cover_letter import select_top_highlights


def generate_application_email_txt(
    profile: dict[str, Any],
    output_path: Path,
    target_role: str | None = None,
    target_company: str | None = None,
    jd_report: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Generate a short, scannable plain-text application email ready for Gmail/Outlook."""
    header = profile["header"]
    name = header["name"].strip()
    role = (target_role or header.get("target_title") or "Junior Engineer").strip()
    company = (target_company or "").strip()

    subject = f"Subject: Application for {role} \u2013 {name}"
    greeting = f"Dear {company} Hiring Team," if company else "Dear Hiring Manager,"

    highlights = select_top_highlights(profile, jd_report=jd_report, limit=2)
    highlight_lines = [f"- {h}" for h in highlights]

    location = (header.get("location") or "").strip()
    transport = (header.get("transport") or "").strip()
    readiness_bits: list[str] = []
    if location:
        readiness_bits.append(f"based in {location}")
    if transport:
        readiness_bits.append(f"with {transport}")
    readiness_clause = f"I am {' '.join(readiness_bits)} and available for an interview at your convenience. " if readiness_bits else ""

    company_clause = f" at {company}" if company else ""
    body_lines = [
        greeting,
        f"I am writing to apply for the {role} position{company_clause}, and I have attached my CV and cover letter for your review.",
        *highlight_lines,
        f"{readiness_clause}Thank you for your time and consideration.",
        f"Best regards, {name} | {header.get('phone', '').strip()} | {header.get('email', '').strip()}",
    ]

    content = subject + "\n\n" + "\n".join(body_lines) + "\n"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(content, encoding="utf-8")

    return {
        "output_path": str(output_path),
        "subject": subject,
        "body_line_count": len(body_lines),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Generate plain-text application email (.txt).")
    parser.add_argument("--profile", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--role", default=None)
    parser.add_argument("--company", default=None)
    args = parser.parse_args(argv)

    profile = json.loads(args.profile.read_text(encoding="utf-8"))
    info = generate_application_email_txt(
        profile=profile,
        output_path=args.out,
        target_role=args.role,
        target_company=args.company,
    )
    print(json.dumps(info, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
