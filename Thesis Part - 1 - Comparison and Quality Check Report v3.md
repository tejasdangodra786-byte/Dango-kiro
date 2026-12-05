# Thesis Part - 1: Comparison and Quality Check Report v3

> **IMPORTANT DISCLAIMER.** Every percentage in this report is an **ESTIMATE** from in-session stylistic analysis (a transparent heuristic script plus a manual reading). It is **NOT a verified AI-detector score** and **NOT a similarity or plagiarism score**. No external AI detector, Turnitin or web service was used. No result below can be guaranteed to match what a real detector reports.

Files compared: `Thesis Part - 1.docx` (original), `Thesis Part - 1 (Revised).docx` (v1), `Thesis Part - 1 (Revised v2).docx` (v2) and `Thesis Part - 1 (Revised v3).docx` (v3). None of the first three was modified. See also `Thesis Part - 1 - AI Content Analysis Report v3`.

## 1. Overall comparison

| Measure | Original | v1 | v2 | v3 |
|---|---|---|---|---|
| Blended manual estimate (approx. % AI-like) | about 39% | about 32% | about 16% | about 10% |
| Heuristic mean (0-100) | 14.0 | 10.7 | 10.2 | 9.0 |
| Scored paragraphs Low / Moderate / High | 465 / 55 / 7 | 493 / 34 / 0 | 518 / 9 / 0 | 526 / 1 / 0 |
| Paragraphs rewritten (cumulative, of 950) | 0 | 490 | 530 | 530 (234 of them reworked again) |

All values are estimates. The v3 figure is a judgement with an uncertainty of about plus or minus 8 points. It is not a detector result.

## 2. Chapter-wise comparison

| Chapter | Heuristic original / v1 / v2 / v3 | Manual est. original / v1 / v2 / v3 |
|---|---|---|
| Chapter 1: Introduction | 18.2 / 14.5 / 12.9 / 12.1 | 45% / 37% / ~20% / ~13% |
| Chapter 2: Review of Literature | 13.3 / 10.1 / 9.9 / 8.4 | 38% / 32% / ~15% / ~9% |
| Chapter 3: Methodology | 11.2 / 7.6 / 7.7 / 7.2 | 30% / 25% / ~15% to 20% / ~10% |
| **Whole document** | 14.0 / 10.7 / 10.2 / 9.0 | 39% / 32% / 16% / about 10% |

## 3. What changed in v3 compared with v2

- 234 paragraphs (63 in Chapters 1 and 3, 171 in Chapter 2) were rewritten again; 228 of them differ from v2 text. The other 296 rewritten paragraphs carry the v2 text unchanged, and the 420 remaining paragraphs (headings, short lines, table, figures) are as in the original.
- 22 of the highest scorers were then edited by hand a second time to break series and uniform sentence lengths.
- Em dashes: 21 in the original, 0 in v1, v2 and v3.

## 4. Reporting-verb and stock-phrase frequency

| Phrase or word | Original | v1 | v2 | v3 |
|---|---|---|---|---|
| showed | 10 | 49 | 13 | 18 |
| carried out | 1 | 12 | 5 | 14 |
| revealed | 21 | 0 | 0 | 0 |
| demonstrated | 53 | 0 | 0 | 0 |
| indicated | 30 | 5 | 1 | 1 |
| reported | 30 | 29 | 14 | 15 |
| found | 4 | 11 | 18 | 18 |
| observed | 14 | 5 | 3 | 2 |
| noted | 3 | 9 | 3 | 3 |
| concluded | 5 | 6 | 5 | 5 |
| Furthermore | 13 | 0 | 0 | 0 |
| Moreover | 2 | 0 | 0 | 0 |
| Additionally | 7 | 0 | 0 | 0 |
| In addition | 4 | 0 | 0 | 0 |
| Overall | 6 | 3 | 0 | 0 |
| In conclusion | 0 | 0 | 0 | 0 |
| comprehensive | 21 | 11 | 0 | 0 |
| holistic | 3 | 3 | 0 | 0 |
| multifaceted | 2 | 2 | 0 | 0 |
| robust | 6 | 6 | 1 | 1 |
| crucial | 2 | 1 | 0 | 0 |
| underscore | 18 | 7 | 0 | 0 |
| highlight the importance | 2 | 0 | 0 | 0 |
| in recent years | 2 | 0 | 0 | 0 |
| play a | 2 | 0 | 2 | 3 |
| serves as | 4 | 0 | 0 | 0 |
| not only | 13 | 3 | 2 | 3 |
| thereby | 53 | 2 | 0 | 0 |
| em dash | 21 | 0 | 0 | 0 |

## 5. Quality check

Output of `qc_check_v3.py`, run again for this report:

```
PASS paragraph count (950)
PASS headings identical 
PASS table identical 
PASS drawings/media (13 drawings)
PASS citations per paragraph (530 rewritten paragraphs)
PASS number tokens 
PASS no emptied paragraphs 
PASS no marker leakage 
PASS untouched paragraphs identical 
INFO 0 rewrite entries identical to original: []
INFO rewritten paragraphs: 530
PASS drawing paragraphs keep text 
PASS no large shrinkage (<60% words) 
PASS every body paragraph >=12 words has a v2/v3 rewrite (0 missing)
PASS no v2 rewrite equals original 
PASS no em dashes in rewritten paragraphs 
PASS paragraphs without a v3 rewrite identical to v2 
INFO v3 rewritten paragraphs: 234 ; changed vs v2: 228
PASS no em dashes anywhere 
OVERALL PASS
```

| Check | Result |
|---|---|
| Paragraph count | original 950, v3 950: PASS |
| Headings | all heading paragraphs identical to the original: PASS |
| Table 3.1 | cell-by-cell match with the original: PASS |
| Figures | 13 drawings in the same paragraphs and 13 media files: PASS |
| Citations | per-paragraph citation list identical to the original for all 530 rewritten paragraphs: PASS |
| Number tokens | every number, percentage, year and n = value present: PASS |
| Coverage | every body paragraph of 12 words or more has a rewrite; none equals the original: PASS |
| Omitted sections | no paragraph under 60% of its original word count; no section omitted: PASS |
| Formatting | no marker leakage, no emptied paragraphs; paragraphs without a v3 rewrite identical to v2: PASS |
| Em dashes | none anywhere in the v3 file: PASS |
| File integrity | opens with python-docx and was rebuilt from the original file |

### 5.1 Word counts

| Chapter | Original | v1 | v2 | v3 | v3 change vs original |
|---|---|---|---|---|---|
| Chapter 1 | 6,241 | 5,944 | 5,862 | 5,974 | -267 (-4.3%) |
| Chapter 2 | 19,864 | 19,138 | 19,236 | 19,259 | -605 (-3.0%) |
| Chapter 3 | 3,794 | 3,569 | 3,498 | 3,549 | -245 (-6.5%) |
| Total | 29,899 | 28,651 | 28,596 | 28,782 | -1,117 (-3.7%) |

### 5.2 Pre-existing issues left unchanged

- Chapter 2 uses the numbers 2.3, 2.4 and 2.5 for two headings each. Headings were not edited. The author may want to renumber them.
- The file has no standalone reference list, so only in-text citations were checked. None was added, removed or invented.

## 6. Plagiarism and similarity

Plagiarism or similarity **cannot be measured in this sandbox**, because no Turnitin or comparable database is available. No similarity percentage is claimed. Similarity risk was reduced by rewording every body paragraph of 12 words or more (twice for 234 of them), changing sentence structure and order, and moving definitions away from textbook wording while keeping all citations. Names, terms, scales and figures must stay the same, so some matching is unavoidable. The author should run the approved checker.

## 7. Paragraphs still likely to be flagged

| Paragraph idx | Section | Words | Heuristic score | Signals |
|---|---|---|---|---|
| 504 | 2.3  | 80 | 28 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.12); no concrete specifics (no number or citation) |
| 281 | 2.2.1 2.2.1 Concept of Depression | 64 | 24 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.41); same opener as previous paragraph; no concrete specifics (no number or citation) |
| 764 | 2.5 Gap 1: Limited Intervention-Based Research in the Indian Context | 84 | 24 | stock phrases: substantial; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.31); no concrete specifics (no number or citation) |
| 17 | 1.1 Depression, Generalized Anxiety Disorder, Academic Streams, and the Indian Context | 90 | 23 | stock phrases: evidence-based; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.34); no concrete specifics (no number or citation) |
| 23 | 1.1 Cognitive Behavioral Therapy, Research Gap, and the Present Study | 98 | 23 | 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.18); no concrete specifics (no number or citation) |
| 36 | 1.2 1.2 Need and Rationale of the Study: | 86 | 23 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.30); no concrete specifics (no number or citation) |
| 3 | 1.1 1.1 Background of the Study: | 126 | 22 | stock phrases: contribute to the; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.37) |
| 30 | 1.1 Cognitive Behavioral Therapy, Research Gap, and the Present Study | 62 | 22 | 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.22); no concrete specifics (no number or citation) |
| 38 | 1.2 1.2 Need and Rationale of the Study: | 68 | 22 | stock phrases: evidence-based; 3 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 173 | 1.8.7 Summary | 68 | 22 | stock phrases: evidence-based; 3 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 259 | 2.1 2.1 Introduction | 86 | 22 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.33); no concrete specifics (no number or citation) |
| 538 | 2.4 2.4 Synthesis of International Literature: | 141 | 22 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.34); no concrete specifics (no number or citation) |
| 825 | 3.1 3.1 Introduction: | 104 | 22 | 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.22); no concrete specifics (no number or citation) |
| 5 | 1.1 1.1 Background of the Study: | 129 | 21 | 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26) |
| 7 | 1.1 1.1 Background of the Study: | 85 | 21 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.37); no concrete specifics (no number or citation) |

Beyond this list, a real detector may flag long literature-review paragraphs that describe studies in the same order, and the standard definitions of depression, anxiety and CBT.

## 8. Limitations and advice

- The v3 figure is a self-assessment by the same method used for the earlier versions. It does not show what any detector would report.
- The heuristic mean changed little (10.2 to 9.0) because it measures surface signals that v2 had already reduced.
- The author should read the text, add personal voice and local examples, check meaning against sources, and run institution-approved AI and similarity checkers before submission.
