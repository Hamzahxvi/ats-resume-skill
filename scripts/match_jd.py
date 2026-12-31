"""JD-driven keyword extraction, match scoring, and profile tailoring."""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path
from typing import Any

from scripts.rules import get_project_technologies, skill_category_rank

# Common English stopwords and generic JD filler terms excluded from keyword scoring
STOPWORDS: set[str] = {
    "a", "an", "and", "are", "as", "at", "be", "by", "for", "from", "has", "have",
    "in", "is", "it", "its", "of", "on", "or", "our", "that", "the", "their", "this",
    "to", "we", "will", "with", "you", "your", "about", "ability", "advantage",
    "all", "also", "any", "based", "build", "candidate", "closely", "collaborate",
    "company", "day", "degree", "develop", "engineer", "engineering", "experience",
    "exposure", "familiarity", "field", "fresh", "good", "graduate", "help", "hybrid",
    "including", "internal", "into", "job", "join", "junior", "key", "knowledge",
    "location", "looking", "maintain", "must", "new", "occasional", "other", "own",
    "plus", "position", "related", "requirements", "responsibilities", "role",
    "senior", "skills", "strong", "support", "team", "title", "track", "understanding",
    "use", "using", "visits", "work", "working", "write", "years",
}

MULTIWORD_KEYWORDS: list[str] = [
    "rest api",
    "rest apis",
    "github actions",
    "ci/cd",
    "unit testing",
    "integration testing",
    "data pipeline",
    "data pipelines",
    "machine learning",
    "web services",
    "code review",
    "code reviews",
    "json schema",
    "docker compose",
    "own transport",
    "computer science",
    "software engineering",
]

TOKEN_PATTERN = re.compile(r"[a-zA-Z0-9][a-zA-Z0-9+#./_-]*")


def _normalize_token(token: str) -> str:
    return token.strip(".,;:()[]{}\"'`!?").lower()


def extract_jd_role(jd_text: str) -> str | None:
    """Extract role title from a 'Job Title: ...' or 'Role: ...' line if present."""
    for line in jd_text.splitlines():
        match = re.match(r"^\s*(?:job\s+title|role|position)\s*:\s*(.+?)\s*$", line, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def extract_jd_company(jd_text: str) -> str | None:
    """Extract company name from a 'Company: ...' or 'Organization: ...' line if present."""
    for line in jd_text.splitlines():
        match = re.match(r"^\s*(?:company|organization|employer)\s*:\s*(.+?)\s*$", line, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def extract_jd_location(jd_text: str) -> str | None:
    """Extract company location from a 'Location: ...' or 'Address: ...' line if present."""
    for line in jd_text.splitlines():
        match = re.match(r"^\s*(?:location|address)\s*:\s*(.+?)\s*$", line, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def extract_jd_keywords(jd_text: str) -> list[str]:
    """Extract normalized technical and domain keywords from a Job Description."""
    lower_text = jd_text.lower()
    keywords: set[str] = set()

    for phrase in MULTIWORD_KEYWORDS:
        if re.search(rf"\b{re.escape(phrase)}\b", lower_text):
            keywords.add(phrase)

    for raw in TOKEN_PATTERN.findall(lower_text):
        tok = _normalize_token(raw)
        if not tok or len(tok) < 2 or tok.isdigit() or tok in STOPWORDS:
            continue
        if "/" in tok and tok != "ci/cd":
            for part in tok.split("/"):
                part = _normalize_token(part)
                if len(part) >= 2 and part not in STOPWORDS:
                    keywords.add(part)
        else:
            keywords.add(tok)

    return sorted(keywords)


def _text_matches_keyword(text_lower: str, keyword: str) -> bool:
    if re.search(rf"(?<![a-z0-9]){re.escape(keyword)}(?![a-z0-9])", text_lower):
        return True
    if keyword.endswith("s") and len(keyword) > 3:
        singular = keyword[:-1]
        if re.search(rf"(?<![a-z0-9]){re.escape(singular)}(?![a-z0-9])", text_lower):
            return True
    return False


def score_text_against_keywords(text: str, keywords: list[str]) -> tuple[int, list[str]]:
    """Return (match_count, matched_keywords) for a single text snippet."""
    lower = text.lower()
    matched = [kw for kw in keywords if _text_matches_keyword(lower, kw)]
    return len(matched), matched


def tailor_profile_to_jd(
    profile: dict[str, Any],
    jd_text: str,
    max_bullets_per_role: int = 4,
    max_projects: int = 2,
    max_bullets_per_project: int = 2,
    max_certifications: int = 4,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Score and prioritize work bullets, projects, skill items, and certifications for a JD."""
    tailored = copy.deepcopy(profile)
    jd_keywords = extract_jd_keywords(jd_text)

    bullet_report: list[dict[str, Any]] = []

    # 1. Prioritize work experience bullets by JD match score (stable tie-break by original order)
    for role in tailored.get("work_experience", []):
        bullets = role.get("bullets", [])
        scored_bullets: list[tuple[int, int, str, list[str]]] = []
        for idx, bullet in enumerate(bullets):
            score, matched = score_text_against_keywords(bullet, jd_keywords)
            scored_bullets.append((score, idx, bullet, matched))

        scored_bullets.sort(key=lambda item: (-item[0], item[1]))
        kept = scored_bullets[:max_bullets_per_role]
        role["bullets"] = [item[2] for item in kept]
        bullet_report.append(
            {
                "role": f"{role.get('title', '')} @ {role.get('company', '')}",
                "kept": [
                    {"bullet": item[2], "score": item[0], "matched": item[3]}
                    for item in kept
                ],
                "dropped_count": max(0, len(scored_bullets) - len(kept)),
            }
        )

    # 2. Prioritize projects by JD match (and prioritize technologies + bullets inside each project)
    project_report: list[dict[str, Any]] = []
    projects = tailored.get("projects") or []
    if projects:
        scored_projects: list[tuple[int, int, dict[str, Any], list[str]]] = []
        for p_idx, proj in enumerate(projects):
            techs = get_project_technologies(proj)
            # Reorder technologies within the project by JD match
            scored_techs = [
                (score_text_against_keywords(t, jd_keywords)[0], t_idx, t)
                for t_idx, t in enumerate(techs)
            ]
            scored_techs.sort(key=lambda x: (-x[0], x[1]))
            ordered_techs = [x[2] for x in scored_techs]
            if "technologies" in proj or "tech_stack" not in proj:
                proj["technologies"] = ordered_techs
            else:
                proj["tech_stack"] = ordered_techs

            # Reorder bullets within the project by JD match
            p_bullets = proj.get("bullets", [])
            scored_pb = [
                (score_text_against_keywords(b, jd_keywords)[0], b_idx, b)
                for b_idx, b in enumerate(p_bullets)
            ]
            scored_pb.sort(key=lambda x: (-x[0], x[1]))
            proj["bullets"] = [x[2] for x in scored_pb[:max_bullets_per_project]]

            combined_text = " ".join([proj.get("name", ""), *ordered_techs, *proj["bullets"]])
            p_score, p_matched = score_text_against_keywords(combined_text, jd_keywords)
            scored_projects.append((p_score, p_idx, proj, p_matched))

        scored_projects.sort(key=lambda x: (-x[0], x[1]))
        kept_projects = scored_projects[:max_projects]
        tailored["projects"] = [x[2] for x in kept_projects]
        project_report = [
            {"project": x[2].get("name", ""), "score": x[0], "matched": x[3]}
            for x in kept_projects
        ]

    # 3. Prioritize technical skill items WITHIN each category while enforcing fixed category order
    ordered_categories: list[tuple[int, int, dict[str, Any]]] = []
    for cat_idx, category_obj in enumerate(tailored.get("technical_skills", [])):
        items = [i for i in category_obj.get("items", []) if str(i).strip()]
        if not items:
            continue
        scored_items = [
            (score_text_against_keywords(item, jd_keywords)[0], item_idx, item)
            for item_idx, item in enumerate(items)
        ]
        scored_items.sort(key=lambda x: (-x[0], x[1]))
        category_obj["items"] = [x[2] for x in scored_items]
        rank = skill_category_rank(category_obj.get("category", ""))
        ordered_categories.append((rank, cat_idx, category_obj))

    ordered_categories.sort(key=lambda x: (x[0], x[1]))
    tailored["technical_skills"] = [x[2] for x in ordered_categories]

    # 4. Prioritize certifications by JD relevance
    certs = tailored.get("certifications", [])
    if certs:
        scored_certs = []
        for idx, cert in enumerate(certs):
            cert_text = f"{cert.get('name', '')} {cert.get('issuer', '')}"
            score, _ = score_text_against_keywords(cert_text, jd_keywords)
            scored_certs.append((score, idx, cert))
        scored_certs.sort(key=lambda x: (-x[0], x[1]))
        tailored["certifications"] = [x[2] for x in scored_certs[:max_certifications]]

    full_profile_text = json.dumps(tailored, ensure_ascii=False)
    matched_count, matched_keywords = score_text_against_keywords(
        full_profile_text, jd_keywords
    )
    missing_keywords = [kw for kw in jd_keywords if kw not in matched_keywords]
    match_score_pct = (
        round((matched_count / len(jd_keywords)) * 100.0, 1) if jd_keywords else 100.0
    )

    report = {
        "jd_keyword_count": len(jd_keywords),
        "matched_count": matched_count,
        "match_score_pct": match_score_pct,
        "matched_keywords": matched_keywords,
        "missing_keywords": missing_keywords,
        "bullet_ranking": bullet_report,
        "project_ranking": project_report,
    }
    return tailored, report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Score and tailor a profile against a JD.")
    parser.add_argument("--profile", required=True, type=Path)
    parser.add_argument("--jd", required=True, type=Path)
    parser.add_argument("--out-profile", type=Path, default=None)
    parser.add_argument("--out-report", type=Path, default=None)
    args = parser.parse_args(argv)

    profile = json.loads(args.profile.read_text(encoding="utf-8"))
    jd_text = args.jd.read_text(encoding="utf-8")
    tailored, report = tailor_profile_to_jd(profile, jd_text)

    if args.out_profile:
        args.out_profile.parent.mkdir(parents=True, exist_ok=True)
        args.out_profile.write_text(json.dumps(tailored, indent=2), encoding="utf-8")
    if args.out_report:
        args.out_report.parent.mkdir(parents=True, exist_ok=True)
        args.out_report.write_text(json.dumps(report, indent=2), encoding="utf-8")

    print(
        f"JD Match: {report['match_score_pct']}% "
        f"({report['matched_count']}/{report['jd_keyword_count']} keywords)"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
