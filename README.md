# ats-resume-skill

![Unlimited Job Applications](assets/unlimited_job_applications.jpg)

*"I am the bone of my resume..." — generate 1-page ATS CVs, formal cover letters, and application emails in one run.*

Clean, automated, ATS-friendly **1-page Resume/CV, Cover Letter & Application Email generator** tailored specifically for **fresh graduates and junior candidates**.

Outputs a complete, per-job application bundle in `output/<Role_Specific>/` with strict schema validation, JD-driven keyword tailoring, and automated QA gates across all three deliverables.

## Core Rules (Enforced in Schema & QA Gates)

1. **Strict 1-Page ATS Format:**
   - Single-column `.docx` in **Arial** (`Name` 15pt Bold, `Headings` 10.5pt Bold ALL-CAPS with thin bottom border, `Body` 9.5pt, `0.5 in` margins).
   - No text boxes, no multi-column tables, and **no photo by default** (`--include-photo` opt-in only).
2. **Per-Job Output Folder & Bundle (`output/<Role_Specific>/`):**
   - When `--out` / `--out-dir` is omitted, automatically creates `output/<Role_Specific>/` (e.g. `output/Junior_Backend_Engineer/`) containing:
     - `<Name>_<Role Specific>_CV.docx` (strict 1-page ATS CV in Arial)
     - `<Name>_<Role Specific>_Cover_Letter.docx` (strict 1-page formal Malaysian cover letter in **Times New Roman 11pt**, justified body paragraphs, thin black sender divider, bold ALL-CAPS subject, numbered paragraphs `2.`–`6.`, and job-source mention; supports English `en` and Bahasa Melayu `bm`)
     - `<Name>_<Role Specific>_Application_Email.txt` (copy-paste-ready `Subject:` + short scannable body for Gmail/Outlook)
3. **Forbidden Content (Hard Failure across CV, Cover Letter & Email):**
   - No `CGPA`, `GPA`, or `PNGK`.
   - No `scholarship` or `biasiswa`.
   - No `Kolej Matrikulasi`, `Matriculation`, or `SPM`.
4. **Short-Tenure Transparency (Hard Failure if Missing):**
   - Any work experience under 18 months automatically includes a bracketed label next to the date range so HR does not mistake it for job-hopping, e.g.:
     - `September 2026 – January 2027 (Internship for 4 months)`
     - `June 2025 – August 2025 (Contract for 3 months)`
5. **Simple, Realistic, Non-Bombastic Tone:**
   - `SUMMARY` must be **2 concise, grounded sentences** tied to the target role.
   - Anti-overclaim linter flags buzzwords such as `proven track record`, `world-class`, `visionary`, `spearheaded`, `production-grade`, `cutting-edge`, and `revolutionized` across the CV, cover letter, and application email.
6. **JD-Driven Tailoring (`--jd`):**
   - Scores keyword overlap against the target Job Description and prioritizes the most relevant work bullets, projects (and their technical stacks), skill items within each category, and certifications while keeping both the CV and cover letter strictly on **1 page**.
7. **Practical Logistics, Fixed Skill Order & Standard ATS Section Order:**
   - Header includes Name, Target Title, Location, Phone, Email, LinkedIn, GitHub, and optional **Own Transport & Driving Licence** (e.g., `Own Transport (Car, Licence D)`).
   - Standard ATS section order (with `TECHNICAL SKILLS` immediately before `WORK EXPERIENCE`):
     1. `SUMMARY`
     2. `EDUCATION` (Degree only, no CGPA, no Matriculation)
     3. `TECHNICAL SKILLS` in exact fixed category order (omitting empty categories):
        `Languages` → `Backend` (or `Backends`) → `APIs` → `Database` → `Data` → `Tools` → `Cloud`
     4. `WORK EXPERIENCE`
     5. `PROJECTS` (optional; each project lists its technical stack inline via `| Tech: ...` and is prioritized by JD match)
     6. `CERTIFICATIONS` (rendered only if non-empty)
     7. `REFERENCES` (omitted completely when empty or `"Available upon request"`; rendered only when named referees are provided)

## Quick Start

```bash
# 1. Create virtual environment and install dependencies
python -m venv .venv
# Windows PowerShell:
.\.venv\Scripts\pip install -r requirements.txt
# macOS / Linux:
# .venv/bin/pip install -r requirements.txt

# 2. Run the end-to-end sample pipeline (creates output/<Role_Specific>/ with CV, Cover Letter & Email)
.\.venv\Scripts\python scripts/run_resume.py \
  --profile data/sample_profile.json \
  --jd data/sample_jd.txt

# 3. Run unit tests
.\.venv\Scripts\pytest -v
```

### CLI Options (`scripts/run_resume.py`)

| Flag | Description |
| :--- | :--- |
| `--profile <path>` | Candidate profile JSON (default: `data/sample_profile.json`) |
| `--jd <path>` | Target Job Description `.txt` for keyword scoring & tailoring |
| `--out <path>` | Optional explicit CV `.docx` path (Cover Letter & Email placed alongside it) |
| `--out-dir <path>` | Optional base output directory (creates `<out-dir>/<Role_Specific>/`) |
| `--include-photo` | Opt-in to render `header.photo_path` on the CV (disabled by default) |
| `--page-size a4\|letter` | Page size for 1-page layout (default: `a4`) |
| `--job-source <source>` | Where the job was found (e.g., `JobStreet`, `LinkedIn`, `MYFutureJobs`, `company website`) |
| `--job-posted-date <date>` | Optional job advertisement date (e.g., `15 December 2026`) |
| `--cover-letter-lang en\|bm` | Formal cover letter language (`en` default, or `bm` for Bahasa Melayu) |
| `--report <path>` | Optional JSON output path for validation, JD match, and QA reports |

## Repository Layout

```text
ats-resume-skill/
├── AGENTS.md
├── README.md
├── requirements.txt
├── schemas/
│   └── resume_profile.schema.json
├── data/
│   ├── sample_profile.json            # Synthetic example (zero real personal data)
│   └── sample_jd.txt
├── scripts/
│   ├── rules.py                       # Shared rules, date & filename formatters, linters
│   ├── validate_profile.py            # Schema + semantic validation
│   ├── match_jd.py                    # JD keyword extractor, scorer, and profile tailor
│   ├── compile_resume_docx.py         # Single-column 1-page Arial CV (.docx) compiler
│   ├── compile_cover_letter.py        # Single-column 1-page Arial Cover Letter (.docx) compiler
│   ├── generate_application_email.py  # Copy-paste-ready Application Email (.txt) generator
│   ├── qa_resume.py                   # Hard QA gates for CV, Cover Letter, and Email
│   └── run_resume.py                  # Single-command pipeline runner
├── skills/
│   └── ats-resume/
│       └── SKILL.md
└── tests/
    └── test_resume_pipeline.py
```

## Fill-in-the-Blank Prompt Template

Copy and paste the template below into your AI assistant to generate a complete tailored 1-page ATS application bundle (`CV.docx`, `Cover_Letter.docx`, and `Application_Email.txt`) from your rough notes and a Job Description:

```text
Use the `ats-resume-skill` repository to build my tailored 1-page ATS application bundle (CV, Cover Letter, and Application Email).

Rules to follow strictly:
- Follow `schemas/resume_profile.schema.json` and `skills/ats-resume/SKILL.md`.
- Keep both the CV and Cover Letter strictly 1 page, single-column Arial, no photo unless I ask.
- Do NOT include CGPA/GPA/PNGK, scholarship/biasiswa, or Kolej Matrikulasi/Matriculation/SPM anywhere.
- Follow exact CV section order: SUMMARY -> EDUCATION -> TECHNICAL SKILLS -> WORK EXPERIENCE -> PROJECTS -> CERTIFICATIONS -> REFERENCES (only if named referees are provided).
- Organize `technical_skills` strictly in this category order (omit any empty category): Languages -> Backend -> APIs -> Database -> Data -> Tools -> Cloud.
- For every role under 18 months, include accurate `start_date`, `end_date`, `employment_type` (Internship/Contract/Part-Time), and `duration_months` so the bracketed tenure label is generated automatically.
- Include relevant `projects` (if any) with explicit `technologies` / `tech_stack` and concise bullets.
- Omit `references` completely unless I provide named referees (do NOT render "Available upon request").
- Keep `summary` to 2 simple, realistic sentences tailored to the JD—no buzzwords or overclaiming.
- Save my profile to `local_profile.json` (gitignored), save the JD to `local_jd.txt` (gitignored), run `scripts/run_resume.py` without `--out` so it creates `output/<Role_Specific>/` containing `<Name>_<Role Specific>_CV.docx`, `<Name>_<Role Specific>_Cover_Letter.docx`, and `<Name>_<Role Specific>_Application_Email.txt`, and confirm 0 QA violations.

=== TARGET JOB DESCRIPTION ===
[Paste the full job posting here]

=== MY ROUGH PROFILE NOTES ===
Full Name: [Your Name]
Target Title: [e.g., Junior Backend Engineer / Graduate Data Analyst]
Location: [City, State]
Phone: [Phone Number]
Email: [Email Address]
LinkedIn: [linkedin.com/in/...]
GitHub / Portfolio: [github.com/... (optional)]
Own Transport & Licence: [e.g., Own Transport (Car, Licence D) — or leave blank]

Education (Degree only):
- [Degree Title, University, Location, Graduation Month/Year]

Technical Skills (group into: Languages, Backend, APIs, Database, Data, Tools, Cloud — leave unused categories blank):
- Languages: [...]
- Backend: [...]
- APIs: [...]
- Database: [...]
- Data: [...]
- Tools: [...]
- Cloud: [...]

Work / Internship / Contract Experience (list role, company, location, start–end month/year, type, and what you actually did):
1. [Role, Company, Location, MMM YYYY – MMM YYYY (Internship/Contract/Part-Time), bullet notes]
2. [Role, Company, Location, MMM YYYY – MMM YYYY (Internship/Contract/Part-Time), bullet notes]

Relevant Projects (optional — include project name, tech stack, and 1–2 concise bullets):
1. [Project Name | Tech: Python, FastAPI, PostgreSQL | What you built and verified]

Certifications (optional — leave blank if none):
- [Certification Name, Issuer, Year]

Named Referees (optional — leave blank to omit the REFERENCES section completely):
- [Name, Title, Company, Contact — or leave blank]
```
