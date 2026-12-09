---
name: "applicant-review-against-tor"
description: "Batch evaluation of applications, bids, EOIs, concept notes or tenders RECEIVED from firms/consultants, scored against a TOR, RFP, RFQ or solicitation. Use to review, score, rank or shortlist multiple applicants/bidders against TOR criteria and produce an auditable scored spreadsheet, a standard blind QA audit, a shortlist and a .docx shortlisting memo. Triggers: \"evaluate the applications against the TOR\", \"score these EOIs\", \"rank the bidders\", \"shortlist consultants/firms\", \"review the proposals we received\", \"tender evaluation\". NOT for reviewing our own draft before submission (proposal-reviewer), individual job-candidate CVs for an internal hire (cv-evaluation), or a single application."
license: MIT
---

# Applicant Review Against a TOR

## Overview

This skill runs a structured, auditable, end-to-end evaluation of **applications received from external firms or individual consultants** (EOIs, concept notes, technical+financial proposals, bids, tenders) against the criteria stated in a **Terms of Reference (TOR), RFP, RFQ or solicitation**. It is designed so the whole result is defensible to a donor or auditor under the procurement rules that apply to the award (e.g. 2 CFR 200 for US federal funding).

It is the procurement sibling of `cv-evaluation`. Key differences from that skill:
- The unit being scored is an **application/firm**, not a single CV. One applicant usually submits **several documents** (EOI, CV(s), budget, registration, conflict-of-interest statement) that must be read and scored together.
- Scoring is against **TOR criteria** (often a weighted scheme), not a hand-built CV rubric.
- Output always includes a **shortlist recommendation**, an **independent QA audit**, and a **shortlisting memo (.docx)** for the award file.

Do NOT confuse with:
- `proposal-reviewer` / `grant-proposal-writing` — reviewing **our own** draft before we submit it.
- `cv-evaluation` — scoring individual **job candidates** for an internal hire.

The workflow has the following phases, all standard (only Phase 7 Option D is on request):
0. Context gathering → plan → **approval**
1. Pre-flight (file access, OneDrive/SharePoint sync, inventory)
2. Extraction (multi-document, bilingual, never truncate)
3. Classification (true application vs non-responsive → zero)
4. Scoring (weighted TOR criteria + optional Profile cross-check)
5. Excel scorecard
6. Verification
7. Independent QA audit (standard): blind re-extraction by a fresh subagent + bias check + human spot-check checklist
8. Shortlisting memo for the award file (standard, .docx only)

**Always show a written plan and get explicit user approval before touching files (Phase 0 → Phase 1).**

---

## PHASE 0 — Context gathering

Read the TOR/RFP in full first. Then confirm the following with the user (AskUserQuestion where there is a real choice). Do not assume.

1. **Which criteria govern scoring?** A TOR often contains *two* different criteria sets:
   - a formal **weighted Evaluation Criteria** block (e.g. Technical 35% / Methodology 30% / Key personnel 20% / Financial 15%), and
   - a qualitative **"Profile of Firm / Individual"** list of must-haves.
   The weighted block is normally what a panel scores and what an auditor expects. Offer: score on the weighted block (primary), on the Profile bullets, or **both side by side** (weighted block drives the ranking; Profile bullets as a secondary audit view). If the weights sum to 100%, use them exactly.
2. **MUST / mandatory items** (e.g. "MUST have ≥5 years' experience in-country", "MUST be registered locally"): treat as a **pass/fail gate**, **score-only with a visible flag**, or **hard exclude**? Default to score-only-with-flag unless the user wants a gate; never silently drop an applicant.
3. **Financial proposal**: scored within its TOR weight (recommended, to honour the TOR), scored separately but not ranked on, or excluded. If scored, judge completeness, correct currency, VAT treatment (TOR usually says exclusive of VAT) and value-for-money relative to the pool — not lowest price alone.
4. **Where are the applications**, and **what languages** to expect (often mixed, e.g. English and French).
5. **Output language** for notes (default English).
6. **Standard deliverables, not choices:** the independent QA audit (Phase 7, Tracks A–C) and the shortlisting memo (Phase 8) are always produced; do not ask whether to include them. Raise the external different-vendor check (Phase 7, Option D) only if the stakes, a contested award or the donor call for it.
7. **Procurement rules**: which rules govern this award (default: US federal Uniform Guidance, 2 CFR 200; otherwise the donor's or your organization's procurement policy). Use them for the disclosures, flags and memo below.

### Build the scoring rubric

From the TOR, build a weighted rubric. Convert each 0–5 raw score to **weighted points** so the maximum is 100 and the percentage is transparent. Example (an illustrative consultancy TOR):

| Criterion | Weight | Raw | Points factor | Max |
|---|---|---|---|---|
| Technical capacity & relevant experience | 35% | 0–5 | ×7 | 35 |
| Proposed methodology & work plan | 30% | 0–5 | ×6 | 30 |
| Key personnel | 20% | 0–5 | ×4 | 20 |
| Financial proposal (local currency, excl. VAT) | 15% | 0–5 | ×3 | 15 |
| **Total** | **100%** | | | **100** |

**0–5 scale (all criteria):** 5 = explicitly demonstrated, strong evidence; 4 = clearly present, minor gaps; 3 = present but limited/indirect; 2 = mentioned but vague/unverifiable; 1 = barely relevant/implied; 0 = no evidence.

### Present the plan for approval

State: the TOR and number of applicants; the full weighted rubric and max; the Profile cross-check (if used); how MUST items and budget are handled; the procurement rules applied; language handling; output format (scorecard .xlsx with QA Audit and Human Spot-check sheets + shortlisting memo .docx); any flags already spotted. **Wait for explicit approval before Phase 1.**

---

## PHASE 1 — Pre-flight

### 1a. File access
Applications usually live in SharePoint/OneDrive or a shared drive. You can only read files in a **connected/mounted folder**. If they are on SharePoint, have the user either sync the folder locally (SharePoint → Sync / "Add shortcut to OneDrive") and connect it, or download the applications into the connected folder. One subfolder per applicant is ideal; a flat folder also works (each file = one applicant).

### 1b. Force-download cloud-only placeholders (critical)
OneDrive/SharePoint files often sync as **online-only placeholders**: they show a size but reads throw `[Errno 22] Invalid argument` / "Invalid argument". Test-read a few files first. If they fail, have the user hydrate them:

```powershell
Get-ChildItem "FOLDER_PATH" -Recurse -File | ForEach-Object { try { [System.IO.File]::OpenRead($_.FullName).Dispose(); Write-Host "OK $($_.Name)" } catch { Write-Host "FAIL $($_.Name)" } }
```

or File Explorer → right-click folder → **"Always keep on this device"**. Wait for confirmation, then re-test.

### 1c. Filename quirks
On Linux FUSE mounts, filenames with **double spaces** can throw `[Errno 22]`. If extraction fails on such a file, work from a renamed copy (collapse multiple spaces to one) rather than editing the user's original.

### 1d. Inventory
List each applicant folder and its documents. Report the count and confirm it matches what the user expects. Exclude obvious non-submission files (e.g. the transmittal `Email.pdf`) from scoring, but keep them for reference.

---

## PHASE 2 — Extraction

For each applicant, extract the **full text of every substantive document** (EOI/proposal first, then CV(s), budget, registration, COI statement). Treat the folder as **one application**.

Priority order, stop at first good result (>100 chars):
1. `pdftotext -layout` (PDFs) — `-layout` preserves budget tables.
2. `python-docx` or LibreOffice → txt (DOCX). For `.doc`, convert with LibreOffice first.
3. `openpyxl` for `.xlsx` budgets.
4. Tesseract OCR with the languages confirmed in Phase 0 (e.g. `-l fra+eng`) for scanned PDFs — flag as OCR.

**Never truncate** extracted text; a decisive qualification may appear late in a 120-page offer. Use batching for context, not truncation.

**Watch for flattened tables.** A DOCX→txt conversion can silently drop a table, budget tables included. If a key figure (budget total, team table) seems missing, re-extract that file via **DOCX→PDF→`pdftotext -layout`** before concluding it is absent. Save all extracts to a JSON keyed by applicant.

Handle the **languages confirmed in Phase 0** (e.g. English and French) natively; score each document in its own language.

---

## PHASE 3 — Classification

Decide per submission: **true application** (an EOI/proposal/bid that responds to the TOR) vs **non-responsive** (a bare CV/résumé with no methodology, work plan or budget; a wrong attachment; a duplicate). Non-responsive submissions are **scored zero on every criterion, flagged ZERO, and retained** in the output to preserve the count — do not spend scoring effort on them. Note the reason in the notes column.

---

## PHASE 4 — Scoring

For each true application, read the whole folder and score 0–5 on each weighted criterion, then apply weights. Write a **≤100-word, evidence-based justification** citing specifics from the submission: named donors/clients, years, regions, team composition and named personnel, methods (sampling approach, analytical methods, frameworks named in the TOR), and the budget figure and currency. Name 1–2 strengths and 1 key gap.

If scoring **both** criteria sets, also score the Profile bullets 0–5 on a second sheet as an audit cross-check; the weighted block drives the ranking.

**Flags to record:** MUST-item miss (e.g. not located in-country; <required years); perceived conflict of interest or incumbency (e.g. the applicant previously did related work for the client — a disclosure item under the applicable procurement rules (e.g. 2 CFR 200), not automatically a score penalty); missing/!= currency or VAT-inclusive budget; unusual payment terms (e.g. large % demanded up front); data-quality issues (OCR, flattened table).

Apply skepticism and state uncertainty: scores are the evaluator's professional judgement on **documented evidence only**. If the top two are within a point or two, say so and recommend interviews/clarifications (most TORs permit this).

---

## PHASE 5 — Excel scorecard

Read the `xlsx` skill before building. Produce one `.xlsx` with **zero formula errors** (recalculate with the xlsx skill's `recalc.py` and fix any `#REF!/#DIV0!` etc.). Use formulas for weighted points and totals, not hardcoded values.

Sheets:
- **Scores** — ranked by weighted total descending; columns: Rank (★ for shortlist), Applicant, raw 0–5 per criterion, weighted points per criterion (formulas), Total (/100), Budget, Notes (≤100 words), Data-Quality/Flag. Gold fill = recommended shortlist (default top 3, or a natural break); grey = ZERO; light alternating fill otherwise. Freeze header and first columns.
- **Profile Audit View** (if used) — the qualitative TOR bullets scored 0–5, with MUST items marked, and a per-applicant flag note.
- **Legend & Criteria** — the weighted rubric and max, the 0–5 scale, colour/flag key, and a methodology + audit-notes block (sources used, financial treatment, languages, and the **specific flags to resolve before award**).
- **QA Audit** and **Human Spot-check** — always included; populated in Phase 7.

Model the layout on the client's prior scorecard when one exists (e.g. a scorecard from a previous procurement) so it is familiar to reviewers. Save to the connected folder and share it.

---

## PHASE 6 — Verification

Re-check the top applicants' factual claims against source text yourself; run a consistency scan across all applicants; confirm every budget figure (re-extract if a table was flattened); confirm MUST flags. This is the evaluator's own check; the independent check is Phase 7.

---

## PHASE 7 — Independent QA audit (standard)

**Always run Tracks A, B and C; this is a standard step, not an add-on, and the shortlist is not final until it is done.** Option D runs only on request.

Purpose: catch factual errors in the evaluation (misread years, wrong budget, wrong country, a missed team member) before the shortlist goes on file. It does not re-judge quality; it tests whether the **facts the scores rest on** are right.

Independence comes from four things, in this order of importance: (1) the checker is **blind** to the evaluator's scores, notes, claims and conclusions; (2) it **re-extracts from the original files** with its own methods, so it does not inherit the evaluator's extraction errors; (3) every disagreement is **settled against quoted source text**, never by deferring to either side; (4) a **human** spot-checks the shortlist. The checker runs on the **same model as the evaluator**: model diversity adds little within one vendor, and the same model gives the most accurate extraction on long, French, OCR or table-heavy documents. Describe it accurately everywhere (scorecard, memo): "a blind second extraction by a separate instance of the same model", not "a different model verified it".

### Track A — Blind re-extraction by a fresh subagent

1. **Freeze your claims first.** Before launching the checker, write the evaluator's claims file: for each genuine applicant, the factual claims the scores rely on, using the field list below. Save it (e.g. `qa_evaluator_claims.json`). Do not edit it after you see the checker's output.

2. **Launch a fresh subagent** with the Agent tool:
   - Use a **fresh general-purpose agent, never a "fork"**. A fork inherits the whole conversation and would see your scores and reasoning, which destroys the blindness.
   - Set the **model explicitly to the evaluator's model** (e.g. `opus` when Opus evaluates), so a configured default subagent model is not silently used instead.
   - The brief is the only context it gets. Include **only**: the paths to the applicant folders (originals; read-only), the field list, the output schema and file path, and the method instructions below. **Do not include** scores, ranks, notes, the shortlist, your claims file, your extraction JSON, the TOR scoring rubric, or any opinion about any applicant. Tell it not to score, rank or evaluate.
   - Method instructions for the checker: read every substantive file in each folder (ignore transmittal emails); extract text itself (`pdftotext -layout`; DOCX→PDF→`pdftotext -layout` for tables; OCR with the Phase 0 languages, e.g. `fra+eng`, for scans); never truncate; handle the Phase 0 languages; for each field give the value, a verbatim quote of ≤25 words, the file name and page; write "Not stated" when the documents do not contain it; never infer a value that is not written.
   - **Field list (per applicant folder):** (a) does the submission include an EOI/proposal with methodology, work plan or budget responding to the TOR (Y/N); (b) lead/principal name; (c) lead's stated years of relevant experience; (d) lead's highest degree and field; (e) donors/clients named; (f) any prior assignment for the contracting organization; (g) country of headquarters/registration and stated in-country presence; (h) budget grand total, currency, and VAT basis (excl./incl., HT/TTC) plus any payment terms; (i) named key personnel and roles; (j) conflict-of-interest declaration present (Y/N, quote).
   - Have it **write its results to a JSON file** in the working folder and return only a short summary and the file path. Read the file, not the summary.
   - Subagents run in the background. Wait for the completion notification; never predict or fill in its results.

3. **Compare, cell by cell, in a script or table:** evaluator claim vs checker value → **Match / Mismatch / Not found by checker**. Field (a) independently tests the non-responsive (ZERO) classifications.

4. **Adjudicate every Mismatch and Not found** by going back to the cited file and page. Record the resolution: *evaluator correct*, *checker correct* (= a confirmed evaluator error), *both partly right*, or *ambiguous in source*. Do not resolve by authority or by which instance "seems" more careful.

5. **Decision rules (on confirmed evaluator errors after adjudication, not raw mismatches):**
   - Any confirmed error on a **shortlisted applicant** or on a **MUST flag** → re-check and, if needed, re-score that applicant regardless of count.
   - **≥2 confirmed errors** for one applicant → re-score that applicant.
   - **>20% confirmed errors** across all claims in the pool → systemic concern; re-review the whole pool before finalising the shortlist.

6. Add a **QA Audit** sheet to the scorecard (applicant, field, evaluator claim, checker value, quote, file/page, verdict, resolution) and record the pool's confirmed error rate and any re-scores in the Legend.

### Track B — Bias check (run in the sandbox)

No user action needed. On the scored set: score distribution; language bias (e.g. EN vs FR mean); document-length-vs-score correlation (flag r>0.30 and sanity-check that longer, more polished submissions were not over-rewarded over terse but competent ones); criteria intercorrelation (>0.85 suggests double-counting); and notes on foreign-HQ and zero-scored cases. Exclude ZERO-scored submissions from the correlation statistics. Report findings in the Legend.

### Track C — Human spot-check checklist

The strongest evidence for a donor is a documented human check. Add a **Human Spot-check** sheet listing, for each shortlisted applicant, the 5–7 decisive facts behind its score (e.g. relevant prior assignments, lead qualifications, country of registration, budget total and VAT basis) with the file name and page where each can be verified, and blank columns for *Verified (Y/N)*, *Verified by*, and *Date*. Tell the user that a member of the evaluation committee should complete it before award. The memo states its status (completed or pending).

### Option D — External different-vendor check (only on request)

Use only when the user explicitly wants a check by another vendor's model (e.g. a donor request or a contested award). It costs real user effort and sends applicant documents, including personal data, to a third party. Before doing it: confirm with the user; have them check the organization's AI/data policy and the vendor's data-use terms (free API tiers may allow the provider to use submitted content); redact personal data where practical.

The Cowork sandbox cannot reach external model APIs, so generate a **self-contained local Python script** plus its inputs into the user's folder; the user runs it with their own API key (never shared with you). Script requirements: key from an env var; auto-detect the newest available model rather than hardcoding a dated name (exclude retired, embedding, vision, TTS and experimental models); `temperature=0`, generous `max_output_tokens`, reasoning/"thinking" disabled if it corrupts JSON; one call per applicant; tolerant JSON extraction; fail fast on non-transient errors (invalid key, model not found, permission denied, invalid argument) and back off only on overload errors. Provide a README with exact Windows steps (`py -m pip install ...`, `$env:KEY = "..."` with quotes, run from the script's folder). Adjudicate its findings the same way as Track A.

---

## PHASE 8 — Shortlisting memo (standard, .docx only)

**Always produce this memo; it is a standard deliverable, not an add-on.** A one- to two-page Microsoft Word **.docx** memo for the award/procurement file, useful for donor audit under the applicable procurement rules. Deliver it **only as a .docx file** built with the `docx` skill (read it first) — not as a PDF, Google Doc, or Docs/Markdown artifact, and do not offer a PDF copy. Include: purpose; the procurement rules applied; the weighted TOR criteria; applications received (and how many were non-responsive); a ranked results table; the top-N shortlist with brief justifications; **disclosures and flags** (COI/incumbency, location MUSTs, payment-term risks, COI declarations still to confirm); the QA audit, described accurately (blind second extraction by a separate instance of the same model, number of facts checked, confirmed error rate, any re-scores, bias-check findings, and whether the human spot-check is completed or pending); a recommendation and next steps; and a signature block. Keep the top-two-tie caveat if applicable. Validate the .docx (docx skill `validate.py`) and save it alongside the scorecard in the connected folder.

---

## Decision reference

| Situation | Action |
|---|---|
| Files show size but won't open (`Invalid argument`) | Online-only placeholders — have user force-download (PowerShell above); re-test |
| Bare CV/résumé, no EOI/methodology/budget | Non-responsive → score 0 on all criteria, flag ZERO, retain |
| One folder, many documents | One application; EOI/proposal is primary; read CV+budget+registration+COI; score as a whole |
| Budget total seems missing from DOCX | Re-extract via DOCX→PDF→`pdftotext -layout` before concluding it is absent |
| Applicant previously did related work for the client | Disclose as perceived COI/incumbency under the applicable procurement rules; do not auto-penalise the score |
| Foreign HQ vs a "located in-country" MUST | Flag the MUST; apply the user's chosen gate rule; confirm registration before award |
| Budget marked TTC where TOR says excl. VAT; or fees-only | Note non-compliance; score financial accordingly; do not silently normalise |
| Top two within ~1–2 points | State the tie; recommend interviews/BAFO as the TOR permits |
| Launching the QA checker | Fresh general-purpose agent (never a fork), same model as evaluator, blind brief, freeze your claims first |
| Checker and evaluator disagree | Resolve against the cited file/page; never defer to either instance |
| Confirmed error on a shortlisted applicant or a MUST flag | Re-check and re-score that applicant regardless of count |
| ≥2 confirmed errors for one applicant | Re-score that applicant |
| >20% confirmed errors across the pool | Systemic concern; re-review the whole pool before finalising |
| User or donor wants a different-vendor check | Option D only, after data-policy check; local script; same adjudication |

## Notes on tooling
- Weighted points and totals: use Excel **formulas**; recalc and verify zero errors with the xlsx skill.
- Subagent results arrive as a notification; read the JSON file it wrote rather than relying on its summary.
- Windows/PowerShell (Option D only): env vars are per-window; quote values; many users invoke Python as `py`.
- Keep the user's originals untouched; work from copies and write outputs to the connected folder.

