# MET Handbook: Quality-Control Report

Dango_Psych by Tejas Dangodra

## Files

| File | Content | Approx. words |
|---|---|---|
| MET_HANDBOOK_COMPLETE.html | **All-in-one edition**: the home page and all five parts in one file, with in-page navigation. Use this on phones, in e-mail or WhatsApp attachments, or in any preview window where links to other files cannot open | 86,000 |
| MET_HANDBOOK_HOME.html | Dashboard: introduction, how to use, five part cards with "opened" indicators, direct links to every session of both programmes, title search across all parts, full table of contents, references link | 1,100 |
| MET_PART_1_FOUNDATIONS.html | Chapters 1–13: introduction, history, MI vs MET, motivation, MI theory, TTM (each stage separately), self-efficacy, SDT, cognitive-behavioural aspects, ambivalence, further foundations, change mechanisms, evidence | 16,500 |
| MET_PART_2_PRINCIPLES_TECHNIQUES.html | Chapters 14–24: spirit and five principles, competencies and traps, change talk, reflective listening in depth, 30 technique cards using headings A–P, sustain talk and discord, FRAMES / 5 As / 5 Rs, clinical challenges | 22,000 |
| MET_PART_3_NIMHANS_12_SESSION.html | Chapters 25–28: provenance, structure, monitoring, 12 sessions × 24 headings, fidelity checklist, record sheet | 19,600 |
| MET_PART_4_PROJECT_MATCH_4_SESSION.html | Chapters 29–33: background, PFR, 4 sessions × 24 headings, SO and special problems, fidelity, outcome, comparison chapter | 7,400 |
| MET_PART_5_CLINICAL_APPLICATION_WORKSHEETS.html | Chapters 34–49: assessment, feedback, formulation, six substance chapters, five cases, safety and ethics, monitoring and documentation, 49 bilingual worksheets, viva, glossary, references | 19,400 + worksheets |

The total is about 86,000 words, compared with about 30,000 in the previous single-file handbook.

## Major revisions

1. The handbook was split into a home page and five parts. Every part has a home button, links to the previous and next parts, a side table of contents (chapters, sections and technique cards), in-part search, expand/collapse controls and print styling.
2. Theory chapters follow the 15-part academic structure and are written as full prose.
3. Every technique has a card with headings A–P, a realistic dialogue and correct and incorrect examples. Most cards also have trainee exercises.
4. The NIMHANS-based programme is now the primary framework (Part 3). Each of the 12 sessions uses the requested 24 headings.
5. The Project MATCH protocol is kept complete (Part 4) and was rechecked against the original manual. It covers sessions at weeks 1, 2, 6 and 12, the breath-alcohol limit of 0.05, the two-session limit for the significant other, no skills training, the handwritten note, the abstinence commendation and advice-against-moderation wording, the missed-appointment procedure and the eight-element termination.
6. A comparison chapter (Part 4, Chapter 33) covers shared elements, differences, suitability, limitations and how to choose a protocol.
7. Separate substance chapters cover alcohol, opioids (expanded for Indian settings: overdose after loss of tolerance, opioid agonist treatment, injecting, NDPS Act), tobacco, cannabis, stimulants and polysubstance use.
8. Worksheets 41–49 are new. They are built on the Indian manual's own tools: the four-box motivational balance, the 5 Rs, fears about stopping, the HALT/craving log, refusal, red-flag thoughts, daily routine, the family tips and problem-solving steps. Print controls work for a single worksheet or all worksheets, in English, Hinglish or both.
9. Source labels are used throughout: [NIMHANS source], [Project MATCH source], [Supplementary elaboration] and [Handbook adaptation].

## Sources reviewed

- The Indian manual *Psychosocial Interventions for Persons with Substance Abuse* (editor Pratima Murthy; 172 pages). All chapters relevant to MET were read: planning, brief intervention, MET, relapse, follow-up, groups, family, assessment and individual counselling.
- The Project MATCH MET manual. The repository has three further copies of it: two newly added PDFs that are identical copies and the Google Books scan.
- Miller's 1995 MET manual for drug abusers.
- The Yale (FIRST) MET manual.
- The adolescent cannabis MET/CBT5 manual.
- *Motivational Interviewing*, 4th edition (spirit, four tasks and terms checked against the text).
- The MI in health care, MI in psychological problems (3rd ed.) and MI skills workbook books.
- The earlier AI-generated MET handbooks in the repository were not used as sources.

## Source limitations (important)

1. **The NIMHANS 12-session sequence is compiled.** The Indian manual describes MET in two phases and says that the first MET session focuses on feedback and that MI should be repeated in every session. It does not print a numbered 12-session plan or a session length. Part 3 arranges the manual's content into 12 sessions, and Part 3, Chapter 25 states this clearly. Session durations are marked as handbook suggestions. Check the sequence against the department's plan.
2. **Phase 3 (Sessions 9–12) combines MET with the Indian manual's relapse-prevention content.** Project MATCH MET excluded skills training, so this combination is labelled as an adaptation.
3. **The 12-session arrangement has not been tested as a protocol.** It is labelled as preliminary evidence.
4. **References marked [verify]** need checking before formal citation:
   - publisher and year of the Indian manual and its chapter page ranges;
   - the author list of the 2019 national survey;
   - the publication number of the CYT manual.
   DOIs of all journal articles were checked against Crossref.
5. **The Hinglish has not been back-translated or tested with patients.**
6. **Print layout (A4 pagination) could not be tested.** No browser could run in this environment. Print-mode switching was tested in jsdom.

## Checks performed

- All-in-one edition: 614 links and table-of-contents entries were clicked in a simulated browser. Each one opened the correct part and section. Search and worksheet printing also work.

- jsdom load of all six files: no script errors, no duplicate IDs.
- 590 internal and cross-file links checked. Every target file and anchor exists, including worksheet anchors generated at run time.
- No leftover markup, no "undefined", and no source-file or repository names in the content.
- The brand string appears at the start and end of every file.
- 49 worksheets render, each with an English and a Hinglish version.
- Print buttons set the correct modes for all worksheets or one worksheet, in each language.
