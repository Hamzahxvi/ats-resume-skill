"""Validate resume profile JSON against schema and fresh-grad ATS rules."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from jsonschema import Draft202012Validator, FormatChecker

from scripts.rules import (
    SHORT_TENURE_THRESHOLD_MONTHS,
    compute_duration_months,
    find_forbidden_content,
    get_project_technologies,
    iter_strings,
    parse_year_month,
)

DEFAULT_SCHEMA_PATH = (
    Path(__file__).resolve().parent.parent / "schemas" / "resume_profile.schema.json"
)


def load_schema(schema_path: Path = DEFAULT_SCHEMA_PATH) -> dict[str, Any]:
    return json.loads(schema_path.read_text(encoding="utf-8"))


def validate_profile(
    profile: dict[str, Any],
    schema_path: Path = DEFAULT_SCHEMA_PATH,
) -> tuple[bool, list[str]]:
    """Validate a profile dictionary against JSON Schema and semantic rules."""
    errors: list[str] = []

    if not isinstance(profile, dict):
        return False, ["Profile root must be a JSON object."]

    schema = load_schema(schema_path)
    validator = Draft202012Validator(schema, format_checker=FormatChecker())
    for err in sorted(validator.iter_errors(profile), key=lambda e: list(e.path)):
        loc = ".".join(str(p) for p in err.path) or "$"
        errors.append(f"Schema error at {loc}: {err.message}")

    # Deep forbidden-content scan across all string fields
    for loc, text in iter_strings(profile):
        for finding in find_forbidden_content(text):
            errors.append(
                f"Forbidden content at {loc} ({finding['match']!r}): {finding['message']}"
            )

    # Validate work experience dates & short-tenure metadata
    work_items = profile.get("work_experience", [])
    if isinstance(work_items, list):
        for idx, role in enumerate(work_items):
            if not isinstance(role, dict):
                continue
            start_date = role.get("start_date")
            end_date = role.get("end_date")
            emp_type = role.get("employment_type", "")
            explicit_months = role.get("duration_months")
            if isinstance(start_date, str) and isinstance(end_date, str):
                try:
                    sy, sm = parse_year_month(start_date)
                    if end_date.strip().lower() != "present":
                        ey, em = parse_year_month(end_date)
                        if (ey, em) < (sy, sm):
                            errors.append(
                                f"work_experience[{idx}]: end_date ({end_date}) is earlier than start_date ({start_date})."
                            )
                    months = compute_duration_months(
                        start_date=start_date,
                        end_date=end_date,
                        explicit_months=explicit_months,
                    )
                    if months < SHORT_TENURE_THRESHOLD_MONTHS and not str(emp_type).strip():
                        errors.append(
                            f"work_experience[{idx}]: duration is {months} months (< 18 months) "
                            "and requires employment_type for short-tenure transparency."
                        )
                except ValueError as exc:
                    errors.append(f"work_experience[{idx}]: {exc}")

    # Validate projects each list at least one technical skill/technology
    projects = profile.get("projects", [])
    if isinstance(projects, list):
        for idx, proj in enumerate(projects):
            if isinstance(proj, dict) and not get_project_technologies(proj):
                errors.append(
                    f"projects[{idx}]: must specify at least one item in 'technologies' or 'tech_stack'."
                )

    deduped = list(dict.fromkeys(errors))
    return len(deduped) == 0, deduped


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Validate a resume profile JSON.")
    parser.add_argument("--profile", required=True, type=Path, help="Path to profile JSON")
    parser.add_argument(
        "--schema",
        default=DEFAULT_SCHEMA_PATH,
        type=Path,
        help="Path to JSON Schema file",
    )
    args = parser.parse_args(argv)

    profile = json.loads(args.profile.read_text(encoding="utf-8"))
    ok, errors = validate_profile(profile, schema_path=args.schema)
    if ok:
        print(f"VALID: {args.profile}")
        return 0
    print(f"INVALID: {args.profile} ({len(errors)} error(s))")
    for err in errors:
        print(f"  - {err}")
    return 1


if __name__ == "__main__":
    sys.exit(main())
