# applicant-review-against-tor

A Claude skill that scores a batch of applications received from firms or consultants (expressions of
interest, proposals, bids, tenders) against the criteria in a Terms of Reference (TOR), RFP, RFQ or
other solicitation, and produces an auditable scorecard and a shortlisting memo. It is built for
organizations that procure services with donor funding and need an evaluation record that holds up to
a donor or auditor.

It is the procurement counterpart of [cv-evaluation](https://github.com/pgallagher-nsi/cv-evaluation),
which scores individual job candidates. To review your own draft proposal before you submit it, see
[proposal-reviewer](https://github.com/pgallagher-nsi/proposal-reviewer).

## What you get

1. **An Excel scorecard** with these sheets:
   - **Scores**: applicants ranked by weighted total out of 100, with a 0 to 5 score and weighted points
     for each TOR criterion (as formulas), the budget, a note of up to 100 words citing evidence, and
     flags. The recommended shortlist is highlighted.
   - **Profile Audit View** (optional): the TOR's qualitative "profile of firm" requirements scored as
     a cross-check, with mandatory items marked.
   - **Legend & Criteria**: the rubric, the scale, the flag key, the method and the flags to resolve
     before award.
   - **QA Audit**: the results of the independent fact check (see below).
   - **Human Spot-check**: for each shortlisted applicant, the five to seven facts its score rests on,
     with file and page, with columns for a member of the evaluation committee to record who verified each fact and when.
2. **A shortlisting memo** (Word, one to two pages) for the procurement file: criteria, applications
   received, ranked results, the shortlist with justifications, disclosures and flags, the quality check
   and its results, a recommendation and a signature block.

## How it works

1. **Plan.** Claude reads the TOR and asks which criteria govern scoring, how to treat mandatory
   ("MUST") requirements and the financial proposal, which procurement rules apply, where the
   applications are and which languages to expect. It builds a weighted rubric and waits for your approval.
2. **Read.** It checks it can open the files, then extracts the full text of every document in each
   application (proposal, CVs, budget, registration, conflict-of-interest statement), in the
   languages you named (for example English and French), without truncating.
3. **Classify.** Submissions that do not respond to the TOR (a bare CV, a wrong attachment, a duplicate)
   are scored zero, flagged and kept in the output.
4. **Score and build** the scorecard, then re-check the top applicants' facts and every budget figure.
5. **Independent check**, always run:
   - a fresh Claude instance, blind to the scores, re-extracts the key facts from the original files,
     and every disagreement is settled against quoted source text;
   - a bias check on the scores (language, document length, overlap between criteria);
   - the human spot-check sheet.
6. **Memo**: the shortlisting memo, saved next to the scorecard.

## Safeguards built in

- Scores rest on documented evidence only. Each note cites specifics from the submission, and the
  QA Audit and Human Spot-check sheets give the file and page for each fact.
- No applicant is silently dropped; mandatory-item misses are flagged as you choose (gate, flag or
  exclude).
- Possible conflicts of interest, budgets in the wrong currency or including VAT against the TOR's
  terms, and unusual payment terms are flagged for disclosure, not silently corrected.
- If the top two are within one or two points, the memo says so and recommends interviews or
  clarifications.
- The quality check is described accurately in the outputs: a blind second extraction by a separate
  instance of the same model, not a different model.
- Your original files are not changed; Claude works from copies.

An optional extra check by another AI vendor's model is available on request. Claude writes a script
that you run on your own computer with your own API key.

## Requirements

- Claude with skills and code execution turned on, and the ability to start subagents (as in Claude's
  Cowork mode) for the independent check. The skill was written for Cowork, which can
  open a folder on your computer.
- Claude's built-in `xlsx` and `docx` skills, for the scorecard and the memo.
- Text extraction uses pdftotext, LibreOffice and Tesseract OCR in Claude's workspace.

## Set up

1. Download this repository.
2. Zip the `applicant-review-against-tor` folder (the folder itself, with SKILL.md inside it) and add it
   as a skill in Claude's settings.

There is nothing to configure. Claude asks for the TOR, the rules and the folder each time.

## Use

Put the applications in a folder, ideally one subfolder per applicant, and ask in plain words, for
example:

> Evaluate the expressions of interest in this folder against the attached TOR and recommend a
> shortlist of three.

## Limits

- The evaluation supports the evaluation committee; it does not replace it. The committee should
  complete the human spot-check and review the scores before any award.
- Claude judges what the documents say. It does not verify registrations, references or past
  performance with outside sources.
- Scanned documents are read with OCR, which can misread text; those are flagged.
- Applications contain personal and commercially sensitive data. The optional other-vendor check sends
  them to a third party; check your organization's data policy and the vendor's terms first.
- Claude asks which procurement rules apply and defaults to US federal grant rules (2 CFR 200). It
  applies the rules you name as written in the skill; it is not legal or compliance advice.
- Check the scorecard and memo against the source documents before relying on them.

## License

MIT. See [LICENSE](LICENSE).
