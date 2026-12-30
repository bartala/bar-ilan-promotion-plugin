---
name: bar-ilan-promotion
description: >-
  Guides Bar-Ilan University (אוניברסיטת בר-אילן) faculty candidates through
  preparing their academic promotion, tenure, or new-appointment dossier from
  an existing CV. Produces both official formatted Word (.docx) documents:
  (1) the Hebrew Proposal Form (טופס הצעה לוועדת המינויים) including the
  Academic Achievements Summary Table (טופס ריכוז ההישגים האקדמיים) and
  conditional appendices, and (2) the English Curriculum Vitae formatted for
  the Professional Committee and external referees (הוועדה המקצועית וממליצים).
  Use this skill whenever a user asks to format an academic CV for Bar-Ilan
  University promotion/tenure/appointment, fill out טופס הצעה לקידום אקדמי,
  or convert an existing CV into the Bar-Ilan promotion templates.
---

# Bar-Ilan University Academic Promotion & Appointment Dossier Skill

This skill converts a candidate's existing CV (PDF, DOCX, Markdown, or pasted text) into two submission-ready Bar-Ilan University Word (`.docx`) documents:

1. **Hebrew Proposal Form (`טופס ההצעה`)** — submitted to the Appointments Committee (ועדת המינויים) at the start of the procedure, including `רשימת פרסומים` with source links, `טופס ריכוז ההישגים האקדמיים` (auto-calculated quantitative summary tables), and conditional appendices (`נספח א'`, `נספח ב'`, `נספח ג'`).
2. **English Curriculum Vitae (`CURRICULUM VITAE`)** — used by the Professional Committee (הוועדה המקצועית) and sent to external referees (ממליצים), including the `LIST OF PUBLICATIONS` and `ACADEMIC PROFILE`.

## Reference Specifications

Before starting, consult the exact format specifications relative to this skill directory:
- English CV template & rules: [english_cv_format.md](./references/english_cv_format.md)
- Hebrew Proposal Form template & rules: [proposal_form_format.md](./references/proposal_form_format.md)
- Journal Rankings (SJR & WOK/JIF) & Missing Article Links guide: [journal_rankings_guide.md](./references/journal_rankings_guide.md)
- Structured JSON input schema for generators: [candidate_schema.json](./references/candidate_schema.json)

## Mandatory Privacy & Verification Notice (Display Upfront & at Handoff)

**Before collecting sensitive personal data (Step 1)**, ALWAYS display a clear notice (in the user's language, Hebrew or English) stating:
1. **Cloud AI Processing & Data Sharing Responsibility:** Information shared in this conversation is processed by cloud-based AI models. The user is solely responsible for deciding what personal or sensitive data to share — they may omit sensitive fields (such as Israeli ID number, date of birth, or phone number) and fill them in manually in the exported Word (`.docx`) files.
2. **Verification & Anti-Hallucination Responsibility:** AI-generated drafts and counts may contain errors or hallucinations. The user is solely responsible for thoroughly reviewing and verifying every detail, citation, DOI link, count, and statement in the generated `.docx` files before submitting them to any committee.

## Step-by-Step Workflow

### Step 1: Intake & CV Parsing
1. Present the **Mandatory Privacy & Verification Notice** above.
2. Ask the user for their current CV (file or pasted text) and confirm whether they want both documents generated (default) or only one.
2. Read the CV thoroughly (for `.docx` files, extract text with Python `python-docx` if needed).
3. Extract all available information into the structure defined in [candidate_schema.json](./references/candidate_schema.json).

### Step 2: Gap Analysis & Targeted Interview
Standard academic CVs almost always omit specific administrative fields required by Bar-Ilan University forms. **Never fabricate missing data.** Instead, present a concise, grouped checklist of only the missing fields and ask the candidate to fill them in:

- **Procedure & Rank Metadata**:
  - Procedure type: `מינוי חדש` / `העלאה בדרגה + קביעות` / `העלאה בדרגה` / `ועדה למתן קביעות בלבד`
  - Academic track: Regular research track (`מסלול רגיל`) vs. Parallel teaching track (`מסלול מקביל / מורים` — triggers Appendices A & B)
  - Faculty & Department (Hebrew & English), Proposed Rank, Work Percentage (`% משרה`), Academic Year (`שנת לימודים`)
  - Current tenure status (`קביעות: יש/אין`, and exact start date on the **1st of the month**, typically `01/10/YYYY` or `01/04/YYYY`) and **date/year of last promotion** (required for splitting publications into *Until Last Promotion* vs. *Since Last Promotion*)
- **Personal Details**:
  - Hebrew full name, Israeli ID number (`ת"ז`), Place & Date of birth, Aliyah date (if applicable), Marital status, Phone, Address, Google Scholar URL
  - Family relationship declaration (`קרבה משפחתית לעובד/מתנדב/חבר עמותת האוניברסיטה`: yes/no; if yes, relative's name, relationship, unit, and employment type for `נספח ג'`)
- **Appointments & Supervision Details**:
  - Work percentage for each appointment and exact dates of previous BIU ranks — always formatted as **1st of the month (`DD/MM/YYYY`)**, typically `01/10/YYYY` or `01/04/YYYY`
  - Graduate students (**approved proposals only / הצעות מאושרות בלבד**): separate *completed* vs. *currently supervised*, thesis topic, completion/expected year, and co-supervisor name (if any)
  - Publications derived from supervised theses **without** the candidate as co-author (Section 9ג), and prestigious awards/postdoc fellowships won by advisees (Section 9ד)
- **Grants**:
  - **Split into `Until Last Promotion` (`עד הדרגה האחרונה`) and `Since Last Promotion` (`מהדרגה האחרונה`)** for promotion procedures.
  - Competitive grants: explicitly confirm **PI & co-PIs** (or solo), total amount, and candidate's share **in percentage (`%`)** labeled **`האחוז היחסי של המועמד בסכום הזכייה`** (Hebrew Proposal Form) / **`My share`** (English CV) — **NOT** a monetary split.
  - **Unfunded grant applications** (`הצעות שהוגשו אך לא זכו במימון`): include ONLY in the **Hebrew Proposal Form** (NOT in the English CV).
- **Publications Verification, Missing Links & Journal Rankings** (see [journal_rankings_guide.md](./references/journal_rankings_guide.md)):
  - **Mandatory separation (for promotion)**: Split ALL refereed categories (**books, edited books, chapters in books, articles, book reviews**), **grants**, and **conferences** into *Until Last Promotion* vs. *Since Last Promotion*.
  - Order publications **oldest to newest**. Books must include total page count; chapters must include page range (`pp. X-Y`). Hebrew publications in English with **`(HEB)`** appended.
  - Confirm **authorship role** for each refereed journal article (`sole` / `first_or_senior` / `equal` / `other`) for accurate counts in `טופס ריכוז ההישגים האקדמיים`.
  - **Missing DOI / Source Links (proactive enrichment)**: Place a working **DOI / URL** under each publication. Proactively search for verified `https://doi.org/...` or official publisher URLs for missing links (**never invent a DOI**).
  - **Journal Rankings (separate line under each journal article)**: Look up **SJR** metrics from `scimagojr.com` (Category, Rank/Total e.g. `4/200`, Quartile `Q1`–`Q4`). For **ISI (Web of Science / JIF)** (`jcr.clarivate.com`, requires login), ask the candidate or leave blank — never guess.
  - **My contribution (`תרומה`)**: Short paragraph on a separate line for collaborative works (do not write long essays).
  - **Accepted / In Press / Forthcoming**: Remind candidate to attach a **one-page** acceptance letter (with publication name noted at top) or provide a **DOI** (replaces letter).
  - **DO NOT list `Papers in Preparation` or `Papers submitted for publication`**. (`REVISED AND RESUBMITTED` is optional in a separate section.)
  - Flag any **translated articles** (`מאמר מתורגם`) — exclude them from publication counts per BIU rules.
  - Classify conference presentations by type (`international` / `lecture` / `poster_other`), location (`israel` / `abroad`), and promotion period (until / since last promotion).
- **NO placeholders & NO form instructions rule**: Never insert `[להשלים...]`, `[To be filled]`, `[TBD]`, or template instruction hints inside generated `.docx` documents. Leave missing values blank after asking the user.
- **Department Chair signature & Section 18 rules**:
  - In the Hebrew Proposal Form, place the Department Chair signature block **at the bottom of the Section 16 page** (NOT at the end of the CV/tables).
  - **Omit Section 18 (`פרופיל אקדמי`)** from the Proposal Form for promotion procedures (New Appointment only, up to 2 pages). For promotion, Academic Profile belongs in the English CV only.

### Step 3: Draft the Academic Profile
- For **Promotion** (English CV, last page): Draft the `ACADEMIC PROFILE` in **first person** ("I..."), synthesizing the candidate's research trajectory, highlighting their most important works and scholarly contribution, and placing **future research plans in a separate final paragraph**.
  - If the proposed rank is **Associate Professor (`פרופסור חבר`) or Full Professor (`פרופסור מן המניין`)**, explicitly emphasize research that achieved **national and international recognition and esteem** and its impact on the field.
- For **New Appointment** (Proposal Form Section 18): Draft the Academic Profile (up to 2 pages) covering the same elements.
- Share the drafted Academic Profile with the candidate for approval or edits before finalizing the `.docx` files.

### Step 4: Generate the Formatted `.docx` Documents
1. Save the complete, validated candidate data to `candidate_data.json`.
2. Run the generator scripts located in `./scripts/` relative to this `SKILL.md` file (generate **both** English CV versions required by the Faculty — with and without contribution & journal rankings):
   - Using `uv` (recommended on local machines — auto-installs `python-docx`):
     ```bash
     uv run ./scripts/generate_english_cv.py candidate_data.json BarIlan_English_CV_With_Rankings.docx
     uv run ./scripts/generate_english_cv.py candidate_data.json BarIlan_English_CV_Clean.docx --no-rankings-and-contribution
     uv run ./scripts/generate_proposal_form.py candidate_data.json BarIlan_Proposal_Form.docx
     ```
   - Or directly with `python3` (in environments where `python-docx` is already installed, such as Claude.ai or ChatGPT Code Interpreter):
     ```bash
     python3 ./scripts/generate_english_cv.py candidate_data.json BarIlan_English_CV_With_Rankings.docx
     python3 ./scripts/generate_english_cv.py candidate_data.json BarIlan_English_CV_Clean.docx --no-rankings-and-contribution
     python3 ./scripts/generate_proposal_form.py candidate_data.json BarIlan_Proposal_Form.docx
     ```

### Step 5: Validation & Final Handoff Checklist
After generating the `.docx` files, verify and report to the user:
1. All three `.docx` files were created cleanly with zero script errors.
2. **Zero placeholders / zero instructions**: No `[להשלים...]`, `[To be filled]`, or template instruction hints remain in the generated forms.
3. **Continuous numbering**: `Accepted for Publication` entries continue the numbering of their parent category; each new category restarts at `1`.
4. **Before/After Last Promotion splits**: Refereed publications (including **chapters in books**), **grants**, and **conferences** are all split into *Until Last Promotion* vs. *Since Last Promotion*.
5. **No `Papers in Preparation` / `Submitted`**: Omitted per BIU 6.5.2026 checklist.
6. **Chair signature placement & Section 18**: Signature block appears right after Section 16; Section 18 is omitted for promotion procedures.
7. **Post-Doctoral row**: Deleted from the Education table if the candidate has no postdoc.
8. **Mandatory attachments reminder**: Remind the candidate to attach one-page acceptance letters (or DOIs) for `Accepted for Publication` papers, and `נספח ג'` only if Section 2 is positive (or `נספח א' + ב'` if on the parallel teaching track).
9. **Final verification disclaimer**: Explicitly remind the candidate that the documents were generated with cloud AI assistance and that they must carefully verify every entry, citation, DOI link, and summary count for accuracy and ensure no AI hallucinations exist before submitting.
