---
name: ats-resume
description: Build and QA-verify a strict 1-page ATS fresh-graduate application bundle (CV .docx, Cover Letter .docx, and Application Email .txt) tailored to a target Job Description.
---

# ATS Fresh-Grad 1-Page Application Bundle Skill

Use this skill when a user provides rough profile notes (or a JSON profile) and an optional Job Description (JD) and wants a clean, realistic, 1-page ATS CV, matching 1-page Cover Letter, and copy-paste Application Email.

## Workflow

1. **Draft the Profile JSON** (save to gitignored `local_profile.json`):
   - Conform strictly to `schemas/resume_profile.schema.json`.
   - Write a grounded, 2-sentence `summary` aligned with the target role. Avoid hype words (`proven track record`, `world-class`, `visionary`, `spearheaded`, `production-grade`, `cutting-edge`, `revolutionized`).
   - Exclude forbidden content completely: no `CGPA`/`GPA`/`PNGK`, no `scholarship`/`biasiswa`, no `Kolej Matrikulasi`/`Matriculation`/`SPM`.
   - Organize `technical_skills` strictly into: `Languages` -> `Backend` (or `Backends`) -> `APIs` -> `Database` -> `Data` -> `Tools` -> `Cloud` (omit empty categories). The compiler places `TECHNICAL SKILLS` immediately before `WORK EXPERIENCE` (`SUMMARY` -> `EDUCATION` -> `TECHNICAL SKILLS` -> `WORK EXPERIENCE` -> `PROJECTS` -> `CERTIFICATIONS` -> `REFERENCES`).
   - For every work role under 18 months, set accurate `start_date`, `end_date`, `employment_type` (`Internship`, `Contract`, `Part-Time`, etc.), and `duration_months` if inclusive, so the compiler renders `(Internship for X months)` / `(Contract for X months)`.
   - Include relevant `projects` (optional) with explicit `technologies` or `tech_stack` and 1–2 concise bullets; `match_jd.py` prioritizes them by JD match to stay strictly 1 page.
   - Include `header.transport` when helpful (e.g., `Own Transport (Car, Licence D)`).
   - Leave `certifications` empty (`[]`) if the candidate has none.
   - Omit `references` unless the candidate provides actual named referees (never render `"Available upon request"`).

2. **Save the Target JD** (if provided) to gitignored `local_jd.txt`.

3. **Run the Single-Command Pipeline:**
   ```bash
   python scripts/run_resume.py \
     --profile local_profile.json \
     --jd local_jd.txt
   ```
   When `--out` / `--out-dir` is omitted, the runner creates `output/<Role_Specific>/` containing:
   - `<Name>_<Role Specific>_CV.docx`
   - `<Name>_<Role Specific>_Cover_Letter.docx`
   - `<Name>_<Role Specific>_Application_Email.txt`

   Only add `--include-photo` if the user explicitly asks for a photo on the CV.

4. **Verify Zero QA Violations:**
   - Confirm `QA PASSED: 0 violations across CV, Cover Letter, and Application Email.`
   - Review the JD match score and missing keywords; refine realistic wording in `local_profile.json` only for skills the candidate genuinely has, then re-run.
