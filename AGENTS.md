# AGENTS.md

Instructions for AI coding agents working in `ats-resume-skill`.

## Purpose
Generate and QA-verify strict 1-page, single-column, ATS-friendly fresh-graduate application bundles (`CV.docx`, `Cover_Letter.docx`, and `Application_Email.txt`) organized in per-job folders (`output/<Role_Specific>/`).

## Non-Negotiable Rules
1. **Never commit real personal data.** Keep candidate profiles and JDs in gitignored files (`local_profile.json`, `local_jd.txt`, `output/`). Tracked samples in `data/` must remain 100% synthetic.
2. **Enforce every rule in both schema and QA gates:**
   - Single-column Arial `.docx` (`Name` 15pt Bold, `Headings` 10.5pt Bold ALL-CAPS with thin bottom border, `Body` 9.5pt, `0.5 in` margins), no text boxes, no multi-column tables, no photo unless `--include-photo` is explicitly requested.
   - Auto-create `output/<Role_Specific>/` when `--out` / `--out-dir` is omitted and emit `<Name>_<Role Specific>_CV.docx`, `<Name>_<Role Specific>_Cover_Letter.docx`, and `<Name>_<Role Specific>_Application_Email.txt`.
   - Reject `CGPA`/`GPA`/`PNGK`, `scholarship`/`biasiswa`, and `Kolej Matrikulasi`/`Matriculation`/`SPM` across CV, Cover Letter, and Application Email.
   - Every work experience `< 18` months must display a bracketed tenure label next to the date range (e.g., `(Internship for 4 months)` or `(Contract for 3 months)`).
   - Keep `SUMMARY` to 2 concise, grounded sentences; never use overclaiming phrases (`proven track record`, `world-class`, `visionary`, `spearheaded`, `production-grade`, `cutting-edge`, `revolutionized`).
   - Optional `PROJECTS` entries must explicitly list their technical stack (`technologies` / `tech_stack`) and fit cleanly on 1 page.
   - `TECHNICAL SKILLS` must appear immediately before `WORK EXPERIENCE` and follow exact category order (omitting empty categories): `Languages` -> `Backend` (or `Backends`) -> `APIs` -> `Database` -> `Data` -> `Tools` -> `Cloud`.
   - Omit `REFERENCES` completely unless actual named referees are provided (never render `"Available upon request"`).
3. **Standard ATS CV Section Order:**
   `SUMMARY` -> `EDUCATION` (Degree only) -> `TECHNICAL SKILLS` -> `WORK EXPERIENCE` -> `PROJECTS` (optional) -> `CERTIFICATIONS` (omit if empty) -> `REFERENCES` (named referees only).

## Verification Commands
- Pipeline: `python scripts/run_resume.py --profile data/sample_profile.json --jd data/sample_jd.txt`
- Tests: `pytest -v`

Always use the project virtual environment (`.venv`) when running Python or pytest.
