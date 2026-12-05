# Thesis Part - 1: AI Content Analysis Report v3 (Third Revision)

> **IMPORTANT DISCLAIMER.** Every percentage in this report is an **ESTIMATE** from in-session stylistic analysis (a transparent heuristic script plus a manual reading). It is **NOT a verified AI-detector score** and **NOT a similarity or plagiarism score**. No external AI detector, Turnitin or web service was used. No result below can be guaranteed to match what a real detector reports.

Document analysed: `Thesis Part - 1 (Revised v3).docx`. It is built on the unmodified original `Thesis Part - 1.docx` (950 paragraphs, 13 figures, Table 3.1), carries the v2 text for 296 paragraphs without change, and has a further rewrite for 234 paragraphs (63 in Chapters 1 and 3, 171 in Chapter 2, plus 22 final hand edits on the highest scorers; paragraphs counted once).

## 1. Result in brief

| Version | Heuristic mean (0-100, estimate) | Blended manual estimate (approx. % AI-like, estimate only) |
|---|---|---|
| Original | 14.0 | about 39% (range 29% to 49%) |
| v1 | 10.7 | about 32% (range 22% to 42%) |
| v2 | 10.2 | about 16% (range 15% to 20%) |
| **v3 (this revision)** | **9.0** | **about 10% (plausible range 6% to 15%)** |

**How the v3 estimate was reached.** The heuristic script moved only from 10.2 to 9.0, because it counts surface signals that v2 had already removed. The manual figure rests on what changed in the text: 228 paragraphs differ from v2, the Chapter 2 paragraphs that were most formulaic (definitions, thematic summaries, study-by-study descriptions) were restructured with different openers, sentence lengths and ordering, and the 22 highest scorers were rewritten again by hand. I lowered the manual point estimate from about 16% to about 10%, a drop of six points, and not further, because 296 paragraphs keep their v2 wording and because a real detector also reacts to the uniformly formal register of an academic thesis, which a rewrite that must keep the meaning cannot remove. The uncertainty is about plus or minus 8 points. This is a reader's judgement and not a measurement.

## 2. Chapter-wise estimate

| Chapter | Original (manual est.) | v1 | v2 | v3 | Heuristic original / v1 / v2 / v3 |
|---|---|---|---|---|---|
| Chapter 1: Introduction | 45% | 37% | ~20% | ~13% | 18.2 / 14.5 / 12.9 / 12.1 |
| Chapter 2: Review of Literature | 38% | 32% | ~15% | ~9% | 13.3 / 10.1 / 9.9 / 8.4 |
| Chapter 3: Methodology | 30% | 25% | ~15% to 20% | ~10% | 11.2 / 7.6 / 7.7 / 7.2 |
| **Whole document** | 39% | 32% | 16% | **~10%** | 14.0 / 10.7 / 10.2 / 9.0 |

Heuristic bands for scored paragraphs (Low / Moderate / High): original 465 / 55 / 7, v1 493 / 34 / 0, v2 518 / 9 / 0, v3 526 / 1 / 0. All percentages are estimates.

Chapter 1 still has the highest heuristic score (12.1) because it is mostly general statements on student mental health with no numbers or citations. Chapters 2 and 3 score lower because they contain citations, sample sizes and measures.

## 3. What was done in v3

- Rewrote 63 Chapter 1 and Chapter 3 paragraphs and 171 Chapter 2 paragraphs that scored above the v2 mean, used definition-style wording, or packed many citations into one paragraph.
- Changed how paragraphs are built: findings or populations open sentences, series of three or four items are split or reordered, and short sentences sit beside long ones. Definitions were put in plainer, more concrete wording.
- Final hand edit of 22 paragraphs (the 15 Chapter 2 paragraphs whose score had risen above the v1 baseline and the highest scorers 170, 825, 43, 57, 789, 734, 764). The heuristic score fell for most of them and stayed level or rose slightly for a few.
- Stock vocabulary stays at zero or near zero: Furthermore, Moreover, Additionally, In addition, Overall, thereby, underscore and em dashes all 0.
- Every citation, number, heading, table and figure was kept as in the original.

## 4. Reporting-verb and stock-phrase frequency

Counts over the whole document, from `style_lint_v2.py`.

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

"showed" (18) and "carried out" (14) rose from v2 (13 and 5) because the v3 rewrites reused them. Both stay under the cap of 25 set for any single reporting verb. "comprehensive" stays at 0 and "robust" at 1.

## 5. Paragraphs still likely to be flagged

No scored paragraph is High or Moderate by the heuristic (all 527 are Low). The fifteen highest are listed below. They are mostly Chapter 1 background and objectives paragraphs with series of items and no number or citation. Rewriting them in your own words, with specifics from your own setting, would help most.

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

A real detector can also flag paragraphs this script scores as Low. Likely candidates are the long literature-review paragraphs that describe study after study in the same order (aim, method, result, implication), the definitions of depression, anxiety and CBT, and the research-gap statements. They were reworded but their content is standard, and standard content tends to resemble other texts.

## 6. Plagiarism and similarity

**Plagiarism or similarity cannot be measured in this sandbox.** Turnitin, iThenticate and similar services need access to their own databases, and none was available. The report therefore gives no similarity percentage.

What was done to reduce similarity risk:

- Every body paragraph of 12 words or more was reworded and no paragraph equals the original text; 234 were reworded a second time in v3.
- Sentence order, openers and grouping were changed, not only synonyms, so source-like phrasing (typical textbook definitions of depression, anxiety and CBT) was moved away from standard wording.
- Citations were kept as author-year in the same paragraphs, so quotation of sources stays attributable. No source or reference was added or invented.
- Limits: technical terms, scale names, study titles, author names and quoted figures must stay identical and will always match other texts. A similarity checker will also match the original thesis if it is already in its database. The author should run the institution-approved checker on the final file.

## 7. Method

1. Each v3 rewrite was written from the original and v2 text and checked against the original for meaning, numbers and citations.
2. Heuristic: `ai_score.py`, unchanged since pass one, run on all four versions.
3. Manual estimate: reading of the highest-scoring and a sample of other paragraphs against the originals. No external tool was used.

## 8. Advice for the author

- Read the v3 text and add your own voice: your reasons for choosing CBT, examples from your institution, and your own interpretation of gaps.
- Rewrite the fifteen paragraphs in Section 5 yourself.
- Check every rewritten paragraph against your sources before submission.
- Run the AI and similarity checkers approved by your institution and treat their numbers as the reference.

## 9. Limitations

- All figures are estimates and not verified detector scores. A fixed target such as 3% cannot be promised.
- The heuristic measures surface signals only, and the manual estimate is subjective.
- Detectors differ, and they can flag polished human prose or miss edited AI text.
