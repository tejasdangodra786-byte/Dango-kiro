# Thesis Part - 1: Comparison and Quality Check Report v2

> **IMPORTANT DISCLAIMER.** Every percentage in this report is an **ESTIMATE** from in-session stylistic analysis (a transparent heuristic script plus a manual reading). It is **NOT a verified AI-detector score**. No external AI detector, web service or API was used. **A score of 3% cannot be guaranteed or verified without a real detector**, and no detector can be promised to agree with these figures.

Files compared: `Thesis Part - 1.docx` (original, unmodified), `Thesis Part - 1 (Revised).docx` (v1) and `Thesis Part - 1 (Revised v2).docx` (v2). See also `Thesis Part - 1 - AI Content Analysis Report v2`.

## 1. Overall comparison

| Measure | Original | v1 | v2 |
|---|---|---|---|
| Blended manual estimate (approx. % AI-like) | about 39% | about 32% | about 15% to 20% (about 16%) |
| Heuristic mean (0-100) | 14.0 | 10.7 | 10.2 |
| Scored paragraphs Low / Moderate / High | 465 / 55 / 7 | 493 / 34 / 0 | 518 / 9 / 0 |
| Paragraphs rewritten | 0 | 490 | 530 |

All values are estimates. The 3% target is not claimed. It cannot be verified without a real detector.

## 2. Chapter-wise comparison

| Chapter | Heuristic original / v1 / v2 | Manual est. original / v1 / v2 |
|---|---|---|
| Chapter 1: Introduction | 18.2 / 14.5 / 12.9 | 45% / 37% / ~20% |
| Chapter 2: Review of Literature | 13.3 / 10.1 / 9.9 | 38% / 32% / ~15% |
| Chapter 3: Methodology | 11.2 / 7.6 / 7.7 | 30% / 25% / ~15 to 20% |
| **Whole document** | 14.0 / 10.7 / 10.2 | 39% / 32% / about 16% |

## 3. What changed in v2 compared with v1

- v2 was written again from the original, not from v1. Every body paragraph of 12 words or more has a rewrite (0 missing) and none equals the original text.
- Sentence structure changed: findings, populations or settings now open many sentences, and long and short sentences are mixed.
- Stock vocabulary is gone: "comprehensive" 21 in the original and 11 in v1, now 0; "underscore" 18 and 7, now 0; "thereby" 53 and 2, now 0; Furthermore, Moreover, Additionally and In addition, now 0.
- Reporting verbs are spread across many verbs, so no single verb carries the document (see the table in Section 4).
- Em dashes: 21 in the original, 0 in v1 and v2.

## 4. Reporting-verb and stock-phrase frequency

| Phrase or word | Original | v1 | v2 |
|---|---|---|---|
| showed | 10 | 49 | 13 |
| carried out | 1 | 12 | 5 |
| revealed | 21 | 0 | 0 |
| demonstrated | 53 | 0 | 0 |
| indicated | 30 | 5 | 1 |
| reported | 30 | 29 | 14 |
| found | 4 | 11 | 18 |
| observed | 14 | 5 | 3 |
| noted | 3 | 9 | 3 |
| concluded | 5 | 6 | 5 |
| Furthermore | 13 | 0 | 0 |
| Moreover | 2 | 0 | 0 |
| Additionally | 7 | 0 | 0 |
| In addition | 4 | 0 | 0 |
| Overall | 6 | 3 | 0 |
| In conclusion | 0 | 0 | 0 |
| comprehensive | 21 | 11 | 0 |
| holistic | 3 | 3 | 0 |
| multifaceted | 2 | 2 | 0 |
| robust | 6 | 6 | 1 |
| crucial | 2 | 1 | 0 |
| underscore | 18 | 7 | 0 |
| highlight the importance | 2 | 0 | 0 |
| in recent years | 2 | 0 | 0 |
| play a | 2 | 0 | 2 |
| serves as | 4 | 0 | 0 |
| not only | 13 | 3 | 2 |
| thereby | 53 | 2 | 0 |
| em dash | 21 | 0 | 0 |

Style lint also found: no "The study" or "This study" paragraph start changed to "It" in v1 or v2, and no paragraph with 3 or more repeated sentence openers.

## 5. Pass-one defects fixed in v2

- **Verb repetition.** v1 raised "showed" from 10 to 49 and "carried out" from 1 to 12. v2 has 13 and 5.
- **Paragraph 463.** v1 changed the subject "The study" to "It". v2 keeps "The study".
- **Paragraph 414 (Hanani et al., 2022).** v1 skipped it. v2 rewrites it. Only the citation "Hanani et al. (2022)" is bold in the original, and the sentence continues in paragraph 415, so the same split and bold span were kept. It is not a fully bold paragraph.
- **Unchanged paragraphs.** Paragraphs that pass one left unchanged now have rewrites.
- **Typos.** The original contains missing spaces, joined words and stray tabs. v2 corrects "steppedcare", "longterm", "artificial-intelligenc" and stray tab characters in the rewritten paragraphs, with no change in meaning.

## 6. Remaining highest-scoring paragraphs

| Paragraph idx | Section | Words | Heuristic score | Reason |
|---|---|---|---|---|
| 623 | 2.4  | 116 | 31 | Study summary built from a series of listed findings; formulaic series and stock term "substantial". |
| 767 | 2.5 Gap 2: Lack of Comparative Studies Across Academic Streams | 84 | 29 | Synthesis statement about disciplines with generic wording ("tailored") and no number or citation. |
| 43 | 1.3 1.3 Statement of the Problem: | 67 | 28 | Problem statement opens with a generic claim ("a growing concern") and uses "evidence-based". |
| 825 | 3.1 3.1 Introduction: | 97 | 28 | Restates the aim in generic terms; list-like series and uniform sentence length. |
| 57 | 1.4 1.4 Objectives of the Study: | 83 | 27 | Closing paragraph of the objectives restating purpose; series and "evidence-based". |
| 270 | 2.2 2.2 Conceptual and Theoretical Background | 75 | 27 | Theory introduction; four listed series, even sentence length, no specifics. |
| 277 | 2.2.1 2.2.1 Concept of Depression | 85 | 26 | Definition of depression with symptom lists; no numbers or citations. |
| 824 | 3.1 3.1 Introduction: | 95 | 26 | Generic statement on methodological rigor in psychology; stock term "multidimensional". |
| 14 | 1.1 Depression, Generalized Anxiety Disorder, Academic Streams, and the Indian Context | 83 | 25 | Background on medical students with four listed series and even rhythm. |
| 23 | 1.1 Cognitive Behavioral Therapy, Research Gap, and the Present Study | 99 | 24 | Gap in earlier work stated in even-length sentences without a citation. |
| 535 | 2.4 2.4 Synthesis of International Literature: | 77 | 24 | Theory-style synthesis of engagement and adherence; three series, no citations. |
| 538 | 2.4 2.4 Synthesis of International Literature: | 142 | 24 | Long cross-cultural synthesis (142 words); four series, no citations. |
| 258 | 2.1 2.1 Introduction | 62 | 23 | Opening rationale for the review; "evidence-based" and "multidimensional". |
| 120 | 1.6 10. Post-Test: | 72 | 23 | Operational definitions lead-in; four series and even rhythm. |
| 300 | 2.2.2 2.2.2 Concept of Generalized Anxiety Disorder | 93 | 23 | Theory overview for GAD; even sentence length (CV 0.17), no specifics. |

## 7. Quality check

Output of `qc_check_v2.py`, run again for this report:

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
PASS every body paragraph >=12 words has a v2 rewrite (0 missing)
PASS no v2 rewrite equals original 
PASS no em dashes in rewritten paragraphs 
OVERALL PASS
```

| Check | Result |
|---|---|
| Paragraph count | original 950, v2 950: PASS |
| Headings | 79 heading paragraphs identical: PASS |
| Table 3.1 | cell-by-cell match with the original: PASS |
| Figures | 13 drawings in the same paragraphs and 13 media files: PASS |
| Citations | per-paragraph citation multiset identical for all 530 rewritten paragraphs: PASS |
| Number tokens | every number, percentage, year, DASS-21 and n = value present: PASS |
| Coverage | every body paragraph of 12 words or more rewritten, 0 missing; no rewrite equal to the original: PASS |
| Omitted sections | no paragraph shrunk below 60% of its original word count; no section omitted: PASS |
| Formatting | no marker leakage, no emptied paragraphs, untouched paragraphs identical: PASS |
| Em dashes | none in rewritten paragraphs: PASS |
| File integrity | `unzip -t` reported no errors; opens with python-docx |

### 7.1 Word counts

| Chapter | Original | v1 | v2 | v2 change |
|---|---|---|---|---|
| Chapter 1 | 6,241 | 5,944 | 5,862 | -379 (-6.1%) |
| Chapter 2 | 19,864 | 19,138 | 19,236 | -628 (-3.2%) |
| Chapter 3 | 3,794 | 3,569 | 3,498 | -296 (-7.8%) |
| Total | 29,899 | 28,651 | 28,596 | -1,303 (-4.4%) |

### 7.2 Pre-existing issues left unchanged

- **Duplicate Chapter 2 heading numbers.** The numbers 2.3, 2.4 and 2.5 each appear on two headings. Headings were not edited, as instructed. The author may want to renumber them.
- Objectives and hypotheses keep their original structure. Where Chapters 1 and 3 repeat them, the repetition was kept to preserve structure.
- No standalone reference list exists in the file, so the check covers in-text citations only. None was added, removed or invented.

## 8. Limitations and advice

- The v2 figure is a self-assessment by the same method as the original, with an uncertainty of about plus or minus 10 points. It does not show that any detector would give 3%.
- The heuristic hardly changed (10.7 to 10.2) because it measures surface signals that v1 had already reduced.
- The author should read the text, add their own voice, examples and local context, check meaning against the sources, and run their institution-approved checker before submission.
