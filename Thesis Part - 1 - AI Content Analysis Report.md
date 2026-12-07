# Thesis Part - 1: AI Content Analysis Report (Original Document)

> **IMPORTANT DISCLAIMER.** Every percentage in this report is an **ESTIMATE** produced by in-session stylistic analysis (a transparent heuristic script plus a manual reading of the full text). It is **NOT a verified AI-detector score**, was not produced by any external AI-detection tool or service, and **cannot prove or disprove authorship**. Polished human academic prose can look AI-like, and lightly edited AI text can look human.

Document analysed: `Thesis Part - 1.docx` (Chapters 1 to 3; 29,899 words; 950 paragraphs; 79 heading paragraphs; 1 table; 13 figures).

## 1. Overall estimate

**Estimated AI-generated or AI-assisted content (original document): about 39% (plausible range 29% to 49%).** This is an estimate, not a verified detector score.

- Heuristic script only (mean paragraph score, word-weighted): 14.0 on a 0 to 100 scale. This is a stylistic-signal score, not a percentage of text, and it under-reads fluent AI prose that avoids stock phrases.
- Manual reading only (word-weighted section estimates): 43%.
- Blended estimate = 70% manual + 30% heuristic (heuristic mean x 2, capped at 100): **39%**.

Reading of the result: Introductory and framing prose (Chapter 1 background, rationale, significance; Chapter 2 conceptual sections, synthesis, gaps and summary; Chapter 3 introductions) shows the strongest AI-like signature. Operational definitions, objectives, hypotheses (with their original inconsistent wording and typos), the sampling facts, the inclusion and exclusion lists, and most per-study literature summaries read as mixed or author-driven.

## 2. Methodology

1. **Extraction.** Every paragraph of the DOCX was extracted with python-docx and classified as heading (all-bold, short), caption, list, body or blank. Headings, captions and blanks are not scored. Paragraphs under 12 words are not scored.
2. **Heuristic scoring** (`work/ai_score.py`, function `score_paragraph`). Each paragraph gets 0 to 100 points from the signals below. Bands: Low below 25, Moderate 25 to 44, High 45 and above.

| Signal | Points |
|---|---|
| Stock AI phrases (e.g. plays a crucial role, in recent years, increasingly recognized, comprehensive, holistic, multifaceted, landscape, robust, foster, serves as, underscores) | 7 each, max 35 |
| Sentence-initial connectives (Furthermore, Moreover, Additionally, Overall, Therefore, In conclusion) | 4 each, max 12 |
| "not only ... but also", "thereby", "serves as" | 5 each, max 10 |
| Formulaic "X, Y, and Z" series | 3 each, max 12 |
| Low burstiness (sentence-length coefficient of variation below 0.45, at least 4 sentences) | up to 16 |
| Long average sentence (over 30 words) | 4 |
| Templated study-summary frame ("Author et al. (YYYY) conducted ... examined ... findings revealed ...") | 5 or 10 |
| Same two-word opener repeated 3 or more times in a paragraph | 6 |
| Same opener as the previous paragraph | 4 |
| Hedging stack (3 or more of may, might, could, suggest, appear, potentially, tend to) | 4 |
| Long paragraph (60+ words) with no number and no citation | 6 |

3. **Manual reading.** The whole text was read chapter by chapter. For each numbered section a manual estimate of the share of text that reads as AI-generated or AI-assisted was assigned from the patterns catalogued in Section 6.
4. **Blending.** Section estimate = 70% manual + 30% min(100, heuristic mean x 2). Chapter and overall figures are word-weighted. Where manual judgement and heuristic differ (usually the manual estimate is higher, because fluent AI prose often avoids the stock phrases the script counts), the manual view carries more weight and the difference is noted in Section 5.
5. **No external tools.** No AI detector, web service or API was used.

## 3. Chapter-wise estimate

| Chapter | Words (scored paragraphs) | Heuristic mean (0-100) | Manual estimate | Blended estimate (approx. % AI-like) | Band |
|---|---|---|---|---|---|
| Chapter 1: Introduction | 5,931 | 18.2 | 49% | **45%** | Moderate |
| Chapter 2: Review of Literature | 19,732 | 13.3 | 43% | **38%** | Moderate |
| Chapter 3: Methodology | 3,730 | 11.2 | 34% | **30%** | Moderate |
| **Whole document** | 29,393 | 14.0 | 43% | **39%** | Moderate |

All figures are estimates, not verified detector scores.

## 4. Section-wise estimate

| Section (heading paragraph index) | Words | Heuristic mean | Manual | Blended est. % | Band |
|---|---|---|---|---|---|
| 1.1 Background of the Study (idx 2) | 2,032 | 27.0 | 70% | 65% | High |
| 1.2 Need and Rationale of the Study (idx 32) | 606 | 19.6 | 60% | 54% | Moderate |
| 1.3 Statement of the Problem (idx 42) | 410 | 14.2 | 55% | 47% | Moderate |
| 1.4 Objectives of the Study (idx 50) | 312 | 29.5 | 30% | 39% | Moderate |
| 1.5 Hypotheses of the Study (idx 59) | 652 | 13.5 | 25% | 26% | Low |
| 1.6 Operational Definitions (idx 82) | 619 | 7.2 | 20% | 18% | Low |
| 1.7 Scope and Delimitations of the Study (idx 123) | 58 | 8.0 | 25% | 22% | Low |
| 1.7.1 Scope of the Study (idx 126) | 127 | 2.5 | 20% | 15% | Low |
| 1.7.2 Delimitations of the Study (idx 135) | 239 | 3.2 | 20% | 16% | Low |
| 1.8 Significance of the Study (idx 149) | 64 | 16.0 | 55% | 48% | Moderate |
| 1.8.1 Theoretical Significance (idx 152) | 70 | 26.0 | 55% | 54% | Moderate |
| 1.8.2 Methodological Significance (idx 155) | 60 | 8.0 | 45% | 36% | Moderate |
| 1.8.3 Clinical and Counselling Significance (idx 158) | 62 | 16.0 | 50% | 45% | Moderate |
| 1.8.4 Educational Significance (idx 160) | 54 | 10.0 | 50% | 41% | Moderate |
| 1.8.5 Societal Significance (idx 163) | 57 | 8.0 | 50% | 40% | Moderate |
| 1.8.6 Policy Significance (idx 166) | 48 | 10.0 | 50% | 41% | Moderate |
| 1.8.7 Significance for Future Research (idx 169) | 125 | 24.5 | 60% | 57% | High |
| 1.9 Organization of the Thesis (idx 175) | 336 | 7.5 | 45% | 36% | Moderate |
| 2.1 Introduction (idx 256) | 562 | 20.6 | 70% | 61% | High |
| 2.2 Conceptual and Theoretical Background (idx 269) | 390 | 23.7 | 65% | 60% | High |
| 2.2.1 Concept of Depression (idx 276) | 783 | 24.0 | 65% | 60% | High |
| 2.2.2 Concept of Generalized Anxiety Disorder (idx 290) | 756 | 21.2 | 62% | 56% | High |
| 2.2.3 Cognitive Behavioral Theory (idx 303) | 727 | 22.6 | 60% | 56% | High |
| 2.3 Introduction (idx 322) | 7,495 | 9.3 | 35% | 30% | Moderate |
| 2.4 Synthesis of International Literature (idx 531) | 826 | 25.5 | 70% | 64% | High |
| 2.5 Critical Analysis of Reviewed Literature (idx 542) | 940 | 19.9 | 65% | 57% | High |
| 2.4 Introduction (idx 558) | 6,064 | 8.7 | 30% | 26% | Low |
| 2.5 Research Gaps Identified from the Review of Literature (idx 760) | 687 | 25.1 | 65% | 61% | High |
| 2.6 Chapter Summary (idx 787) | 502 | 22.3 | 70% | 62% | High |
| 3.1 Introduction (idx 822) | 589 | 33.2 | 70% | 69% | High |
| 3.2 Aim of the Study (idx 831) | 214 | 15.2 | 50% | 44% | Moderate |
| 3.3 Objectives of the Study (idx 836) | 122 | 7.0 | 20% | 18% | Low |
| 3.4 Hypotheses of the Study (idx 843) | 302 | 3.1 | 15% | 12% | Low |
| 3.5 Research Design (idx 863) | 412 | 11.0 | 40% | 35% | Moderate |
| 3.6 Sampling (idx 884) | 175 | 16.9 | 45% | 42% | Moderate |
| 3.6.1 Population of the Study (idx 890) | 254 | 5.3 | 25% | 21% | Low |
| 3.6.2 Sample (idx 896) | 377 | 7.5 | 20% | 18% | Low |
| 3.6.3 Sampling Technique (idx 917) | 288 | 5.7 | 25% | 21% | Low |
| 3.6.4 Inclusion Criteria (idx 925) | 464 | 3.1 | 20% | 16% | Low |
| 3.6.5 Exclusion Criteria (idx 936) | 364 | 5.6 | 20% | 17% | Low |
| 3.6.6 Rationale for Sample Size (idx 945) | 169 | 2.0 | 30% | 22% | Low |

Note: Chapter 2 reuses the numbers 2.3, 2.4 and 2.5 for two different headings each (idx 320/322, 531, 542, 557/558, 760). They are listed separately here by paragraph index. Section 2.3 (International Studies) and 2.4 (Indian studies) mostly consist of per-study summaries, so their blended figures are lower than the surrounding framing sections.

## 5. Paragraph-wise breakdown

Scored paragraphs: 527 (body and list paragraphs of 12 words or more; shorter items are skipped). **Low-likelihood paragraphs: 458 of 520** (heuristic score below 25). Moderate: 55. High: 7. The table lists every Moderate and High paragraph by heuristic score. Scores are estimates.

| Para idx | Section | Words | Opening words | Score | Band | Reasons |
|---|---|---|---|---|---|---|
| 4 | 1.1 | 105 | The transition into higher education represents one of the most ... | 48 | High | stock phrases: serve as, substantial; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.16); no concrete specifics (no number or citation) |
| 6 | 1.1 | 105 | In recent years, higher education institutions have increasingly acknowledged that ... | 57 | High | stock phrases: fostering, holistic, in recent years; stacked connectives: Consequently; not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.13); no concrete specifics (no number or citation) |
| 10 | 1.1 | 92 | Depression is a multifaceted psychological disorder characterized by persistent sadness, ... | 38 | Moderate | stock phrases: multifaceted; not only/but also, thereby or serves as; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.29); no concrete specifics (no number or citation) |
| 11 | 1.1 | 89 | Generalized Anxiety Disorder, in contrast, is primarily characterized by excessive ... | 34 | Moderate | not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.07); no concrete specifics (no number or citation) |
| 14 | 1.1 | 77 | Students enrolled in medical education are often exposed to demanding ... | 33 | Moderate | stacked connectives: In addition; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.17); no concrete specifics (no number or citation) |
| 15 | 1.1 | 86 | In contrast, students from non-medical disciplines experience a different pattern ... | 28 | Moderate | stock phrases: highlight the importance; stacked connectives: Consequently; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.30); no concrete specifics (no number or citation) |
| 17 | 1.1 | 94 | Another challenge within the Indian context is the unequal availability ... | 27 | Moderate | stock phrases: evidence-based; stacked connectives: Consequently; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.34); no concrete specifics (no number or citation) |
| 21 | 1.1 | 105 | Within higher education settings, the application of CBT extends beyond ... | 30 | Moderate | stock phrases: contributed to the, necessitate; stacked connectives: Furthermore; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.39) |
| 22 | 1.1 | 89 | Although the international literature provides substantial evidence supporting the effectiveness ... | 25 | Moderate | stock phrases: substantial; stacked connectives: Moreover; not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 23 | 1.1 | 99 | Another limitation observed in previous research is the tendency to ... | 32 | Moderate | stock phrases: substantially; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.10); no concrete specifics (no number or citation) |
| 28 | 1.1 | 86 | In addition to its theoretical contribution, the study has practical ... | 27 | Moderate | stock phrases: contribute to the, evidence-based; stacked connectives: In addition; 1 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 33 | 1.2 | 90 | The increasing prevalence of depression and generalized anxiety disorder among ... | 41 | Moderate | stock phrases: evidence-based; stacked connectives: Consequently; not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.22); no concrete specifics (no number or citation) |
| 36 | 1.2 | 88 | Another important rationale for the study is the diversity of ... | 29 | Moderate | not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.27); no concrete specifics (no number or citation) |
| 38 | 1.2 | 69 | Cognitive Behavioral Therapy was selected because of its structured, evidence-based, ... | 26 | Moderate | stock phrases: evidence-based; stacked connectives: Moreover; 3 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 51 | 1.4 | 106 | Clearly defined objectives provide a structured framework for systematic inquiry ... | 37 | Moderate | stock phrases: comprehensive, serve as; not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.27); no concrete specifics (no number or citation) |
| 57 | 1.4 | 96 | The above objectives have been formulated to comprehensively assess the ... | 53 | High | stock phrases: comprehensive, ensures that, evidence-based; stacked connectives: Furthermore; not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.09); no concrete specifics (no number or citation) |
| 79 | 1.5 | 144 | Such stream-wise hypotheses facilitate identification of differential patterns of mental ... | 33 | Moderate | stock phrases: emphasize the, tailored; not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.17) |
| 153 | 1.8.1 | 70 | The study contributes to the existing body of knowledge on ... | 26 | Moderate | stock phrases: contributes to the, evidence-based; 2 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 173 | 1.8.7 | 61 | Overall, the present study is significant because it advances psychological ... | 26 | Moderate | stock phrases: evidence-based; stacked connectives: Overall; 3 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 258 | 2.1 | 68 | Within the field of psychology, a comprehensive literature review is ... | 46 | High | stock phrases: comprehensive, evidence-based, multidimensional, serves as; stacked connectives: Consequently; not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 261 | 2.1 | 66 | The literature has been organised thematically to facilitate logical progression ... | 26 | Moderate | not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.16); no concrete specifics (no number or citation) |
| 271 | 2.2 | 80 | Depression and generalized anxiety disorder are among the most prevalent ... | 25 | Moderate | stacked connectives: Therefore; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.17); no concrete specifics (no number or citation) |
| 272 | 2.2 | 87 | Among the various psychological approaches developed to explain emotional disorders, ... | 30 | Moderate | stock phrases: comprehensive, evidence-based, substantial; 1 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 277 | 2.2.1 | 84 | Depression is one of the most prevalent and disabling mental ... | 39 | Moderate | stock phrases: multidimensional; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.09); no concrete specifics (no number or citation) |
| 280 | 2.2.1 | 77 | From the cognitive perspective, depression is associated with distorted patterns ... | 31 | Moderate | not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.18); no concrete specifics (no number or citation) |
| 282 | 2.2.1 | 62 | Physiological manifestations of depression include fatigue, sleep disturbances, appetite changes, ... | 38 | Moderate | stock phrases: comprehensive, emphasizes the, multidimensional; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 286 | 2.2.1 | 92 | Several theoretical perspectives have attempted to explain the development and ... | 31 | Moderate | stock phrases: emphasize the; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26); no concrete specifics (no number or citation) |
| 288 | 2.2.1 | 54 | Understanding depression from cognitive, emotional, behavioural, physiological, and environmental perspectives ... | 25 | Moderate | stock phrases: comprehensive, multidimensional; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series |
| 300 | 2.2.2 | 93 | Several theoretical perspectives have attempted to explain the development and ... | 32 | Moderate | stock phrases: emphasize the; 5 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.35); no concrete specifics (no number or citation) |
| 301 | 2.2.2 | 132 | Among the evidence-based psychological interventions available for anxiety disorders, Cognitive ... | 46 | High | stock phrases: evidence-based, multidimensional; stacked connectives: Consequently; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.22); no concrete specifics (no number or citation) |
| 304 | 2.2.3 | 93 | Cognitive Behavioral Theory (CBT Theory) is one of the most ... | 32 | Moderate | stacked connectives: Consequently; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.11); no concrete specifics (no number or citation) |
| 310 | 2.2.3 | 57 | Cognitive Behavioral Theory also identifies several cognitive distortions that contribute ... | 25 | Moderate | not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.09) |
| 311 | 2.2.3 | 71 | The theory further emphasizes the reciprocal relationship between cognition and ... | 30 | Moderate | stock phrases: emphasizes the; stacked connectives: Thus; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.33); no concrete specifics (no number or citation) |
| 312 | 2.2.3 | 75 | Over the past several decades, Cognitive Behavioral Theory has received ... | 25 | Moderate | stock phrases: evidence-based; 4 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 314 | 2.2.3 | 81 | The present study adopts Cognitive Behavioral Theory as its primary ... | 35 | Moderate | stock phrases: comprehensive, serves as; stacked connectives: Therefore; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 325 | 2.3 | 81 | The effectiveness of Cognitive Behavioral Therapy in the management of ... | 26 | Moderate | stock phrases: evidence-based, substantial; 2 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 332 | 2.3 | 83 | The review of international studies serves as a critical foundation ... | 39 | Moderate | stock phrases: highlights the need, landscape, serves as, underscores; not only/but also, thereby or serves as; no concrete specifics (no number or citation) |
| 334 | 2.3 | 150 | Watkins et al. (2025) investigated the impact of therapist involvement ... | 25 | Moderate | stock phrases: substantially, underscore; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.40) |
| 344 | 2.3 | 116 | Maltoni et al. (2025) explored the clinical utility of individually ... | 30 | Moderate | stock phrases: contributes to the, tailored; stacked connectives: Importantly; uniform sentence length (CV 0.42) |
| 355 | 2.3 | 85 | Methodologically, the study is notable for integrating heterogeneous delivery formats ... | 35 | Moderate | stock phrases: robust, substantial; stacked connectives: Consequently; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 387 | 2.3 | 166 | Atik et al. (2023) evaluated a brief blended Cognitive Behavioral ... | 27 | Moderate | stock phrases: contributes significantly, substantial; not only/but also, thereby or serves as; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.40) |
| 504 | 2.3 | 83 | Overall, results indicated that CBT-based digital interventions produced meaningful reductions ... | 35 | Moderate | stacked connectives: Importantly, Overall; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.17); no concrete specifics (no number or citation) |
| 535 | 2.4 | 80 | International literature also highlights the growing importance of engagement, adherence, ... | 40 | Moderate | stock phrases: underscore; stacked connectives: Consequently; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.14); no concrete specifics (no number or citation) |
| 538 | 2.4 | 140 | Cross-cultural research further demonstrates that CBT retains effectiveness across diverse ... | 28 | Moderate | stacked connectives: Additionally; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.25); no concrete specifics (no number or citation) |
| 539 | 2.4 | 95 | Collectively, the synthesis of international literature establishes several key conclusions. ... | 37 | Moderate | stock phrases: robust, substantially; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.30); no concrete specifics (no number or citation) |
| 545 | 2.5 | 136 | Despite these strengths, several methodological concerns remain. Considerable heterogeneity in ... | 29 | Moderate | stacked connectives: Additionally, Furthermore; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.37); no concrete specifics (no number or citation) |
| 546 | 2.5 | 86 | The rapid expansion of digital and internet-delivered CBT represents one ... | 34 | Moderate | stock phrases: comprehensive; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.04); no concrete specifics (no number or citation) |
| 550 | 2.5 | 74 | Experimental evaluation of structured psychological interventions, particularly CBT, remains comparatively ... | 25 | Moderate | stacked connectives: Therefore; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.15); no concrete specifics (no number or citation) |
| 554 | 2.5 | 62 | Collectively, the critical analysis of reviewed literature reveals a clear ... | 27 | Moderate | stock phrases: offers valuable; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.30); no concrete specifics (no number or citation) |
| 567 | 2.4 | 78 | The limited number of Indian studies evaluating structured psychological interventions, ... | 27 | Moderate | stock phrases: critical need, evidence-based, valuable insight; no concrete specifics (no number or citation) |
| 623 | 2.4 | 138 | Deb, Strodl, and Sun (2023) conducted a multi-institutional cross-sectional investigation ... | 37 | Moderate | stock phrases: substantial, underscore; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.19) |
| 761 | 2.5 | 87 | A comprehensive review of both international and Indian literature demonstrates ... | 30 | Moderate | stock phrases: comprehensive, substantially; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.44); no concrete specifics (no number or citation) |
| 764 | 2.5 | 93 | Although international literature provides substantial empirical evidence regarding the effectiveness ... | 29 | Moderate | stock phrases: substantial; stacked connectives: Consequently; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26); no concrete specifics (no number or citation) |
| 767 | 2.5 | 89 | The reviewed literature indicates that students from different academic disciplines ... | 42 | Moderate | stock phrases: comprehensive, tailored; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.19); no concrete specifics (no number or citation) |
| 775 | 2.5 | 73 | Mental health awareness and psychoeducational programmes have gained increasing attention ... | 30 | Moderate | stock phrases: comprehensive, evidence-based, highlights the need; 1 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 788 | 2.6 | 89 | The present chapter reviewed the theoretical, conceptual, and empirical literature ... | 27 | Moderate | stock phrases: evidence-based; not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 789 | 2.6 | 102 | The review of international literature demonstrated that Cognitive Behavioral Therapy ... | 42 | Moderate | stock phrases: robust; stacked connectives: Furthermore; not only/but also, thereby or serves as; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.20); no concrete specifics (no number or citation) |
| 790 | 2.6 | 88 | The review of Indian literature indicated that depression and anxiety ... | 25 | Moderate | stacked connectives: Consequently; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.32); same opener as previous paragraph; no concrete specifics (no number or citation) |
| 823 | 3.1 | 96 | Research methodology constitutes the scientific framework that guides the systematic ... | 45 | High | stock phrases: ensuring that, serves as; stacked connectives: Consequently; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.23); no concrete specifics (no number or citation) |
| 824 | 3.1 | 107 | In psychological research, methodological rigor assumes particular significance because psychological ... | 38 | Moderate | stock phrases: multidimensional; stacked connectives: Therefore; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.06); no concrete specifics (no number or citation) |
| 825 | 3.1 | 106 | The present investigation focuses on evaluating the effectiveness of Cognitive ... | 48 | High | stock phrases: contribute significantly, evidence-based, substantial; not only/but also, thereby or serves as; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.24); no concrete specifics (no number or citation) |
| 826 | 3.1 | 111 | Considering the objectives of the study and the nature of ... | 27 | Moderate | stacked connectives: Furthermore; not only/but also, thereby or serves as; uniform sentence length (CV 0.16); no concrete specifics (no number or citation) |

### Manual overrides: paragraphs the script scores Low but that read as AI-like

| Para idx | Section | Why flagged on manual reading |
|---|---|---|
| 13 | 1.1 | Balanced "Although ... not uniform ... differ considerably" setup that introduces the medical, paramedical and non-medical contrast; textbook-style framing with no source cited. |
| 24 | 1.1 | Gap-closing sentence ("conceptualized to address these methodological and contextual gaps") is generic and could be pasted into any thesis. |
| 37 | 1.2 | "Although numerous international studies ... comparatively fewer" is a stock gap-statement template. |
| 39 | 1.2 | Restates the design in a "therefore adopts" sentence that repeats 1.1 and 3.5. |
| 47 | 1.3 | Problem statement built as "Therefore, the central problem ... is the lack of systematic comparative evidence" after a chain of "Another important concern" paragraphs. |
| 60 | 1.5 | Generic definition of hypotheses ("not merely as assumptions but as theoretically grounded ...") with no link to this study. |
| 80 | 1.5 | "All hypotheses ... are non-directional in nature, allowing for unbiased statistical testing" is polished boilerplate that conflicts with the plainly worded hypotheses above it. |
| 147 | 1.7.2 | Closing sentence "remains focused, methodologically rigorous, and aligned with the research objectives" is a stock triad. |
| 257 | 2.1 | Definition of a literature review ("fundamental component of scientific inquiry") plus a signposting paragraph for every theme. |
| 323 | 2.3 | "has expanded significantly in response to the growing global burden" is a generic scene-setter. |
| 394 | 2.3 | "The study is theoretically valuable because it highlights ... offering important implications" evaluative closer, repeated after many studies. |
| 403 | 2.3 | "This work expands CBT's conceptual role from clinical treatment to preventive resilience-building" generic evaluative closer. |
| 554 | 2.5 | "Collectively, ... reveals a clear pattern" summary built on a three-part contrast. |
| 828 | 3.1 | Chapter preview listing eleven components, duplicating the Chapter 1 organisation text. |
| 869 | 3.5 | "Overall, the selected research design was considered appropriate ..." formulaic wrap-up. |
| 946 | 3.6.6 | "Determining an appropriate sample size is a crucial aspect of research methodology" generic textbook opener before the specific figures. |

## 6. Recurring AI-like patterns (with examples)

- **Stock openers and scene-setters.** Many sections open with a generic claim about the importance of the topic before any specific content. Examples: idx 3 "Mental health is increasingly recognized as a fundamental component of overall health and human development"; idx 6 "In recent years, higher education institutions have increasingly acknowledged ..."; idx 823 "Research methodology constitutes the scientific framework that guides ..."; idx 946 "Determining an appropriate sample size is a crucial aspect of research methodology ...".
- **Stacked "Overall," / "Collectively," / "Furthermore," transitions.** Paragraph-initial connectives recur at predictable positions: idx 7 "Furthermore, the growing emphasis ..."; idx 30 "Overall, the present study recognizes ..."; idx 40 "Overall, the need and rationale ..."; idx 173 "Overall, the present study is significant because ..."; idx 504 "Overall, results indicated ..."; idx 539 "Collectively, the synthesis ..."; idx 554 "Collectively, the critical analysis ..."; idx 869 "Overall, the selected research design ...".
- **Formulaic triads and long serial lists.** "X, Y, and Z" series appear in almost every paragraph, often with four to six items: idx 6 "reduced concentration, impaired memory, decreased motivation, poor classroom engagement, absenteeism, and diminished academic performance"; idx 173 "advances psychological knowledge, strengthens evidence-based counselling practice, supports educational planning, informs mental health policy, and promotes student well-being".
- **"Not only ... but also" constructions.** idx 4 "Universities not only provide opportunities for academic advancement but also serve as environments ..."; idx 394 "effectiveness depends not only on therapeutic content but also on delivery design".
- **Parallel symptom paragraphs.** Sections 2.2.1 and 2.2.2 use the identical skeleton for depression and GAD: "Emotionally, ...", "From the cognitive perspective, ...", "Behaviourally, ...", "Physiological ... include ...", then "Several theoretical perspectives have attempted to explain the development and maintenance of ..." (idx 286 and 300).
- **Templated study summaries in Chapter 2.** Most entries follow one three-part pattern: "Author et al. (YYYY) investigated/examined/evaluated ... Results indicated ... Methodologically, the study is notable/important/valuable because ..." (idx 334 to 419, e.g. idx 355, 385, 394, 397, 412, 419). The evaluative closer is nearly the same sentence across dozens of studies.
- **Evaluative commentary the cited authors are unlikely to have made.** Closers such as idx 391 "findings underscore iCBT's capacity to overcome barriers" and idx 403 "expands CBT's conceptual role from clinical treatment to preventive resilience-building" read as generated interpretation added after the factual summary.
- **Over-signposting.** Almost every section announces its own structure: idx 261 "The literature has been organised thematically ... The review begins with ..."; idx 274 "The present section therefore reviews ... It begins with ..."; idx 327; idx 828 chapter preview.
- **Repetition across sections.** The study design, DASS-21 use, 600/180 sample or purpose is restated in 1.1, 1.2, 1.3, 1.7.1, 1.8.2, 3.1, 3.2, 3.5 and 3.6 with near-identical phrasing. Objectives (idx 54 to 56 vs 839 to 841) and hypotheses (idx 63 to 76 vs the Chapter 3 list, 15 of 25 Chapter 1 hypothesis-block paragraphs recur at over 90% text similarity) are duplicated between Chapter 1 and Chapter 3.
- **Repeated generic definitions.** Textbook definitions open sections: idx 60 hypotheses, idx 83 operational definitions, idx 124 scope and delimitations, idx 837 objectives, idx 864 research design, idx 885 sampling, idx 897 sample, idx 918 sampling technique. Each follows "X is/refers to ..., it provides ..., it ensures ...".
- **Significance subsections (1.8).** Seven subsections of 48 to 70 words each, all with the same "The study ... Educational institutions can ... / The findings may assist ..." skeleton and nearly equal length (idx 153 to 170), which is a uniform, list-like structure.
- **Repeated sentence frames.** "The present study ..." opens a large share of Chapter 1 and Chapter 3 paragraphs; "Another important ..." / "Another challenge ..." / "Another limitation ..." chain in idx 17, 23, 36, 45; "Within higher education settings, ..." appears in idx 21, 285, 299, 313.
- **Abstract, high-register vocabulary.** multidimensional, multifaceted, comprehensive, evidence-based, robust, substantial, tailored, methodological rigor, conceptual clarity recur in every chapter (e.g. idx 10, 258, 314, 823 to 828).
- **Unnatural or inconsistent phrasing.** The polished generated paragraphs sit beside plainly human, uneven text: objectives and hypotheses with grammar slips ("There is no significant differences", idx 66, 69, 75) and inconsistent capitalisation of Depression/Generalized anxiety (idx 63 to 76); a broken sentence across two paragraphs (idx 414 to 415) with missing spaces ("contexts.Using"); the typo "artificial-intelligenc" (idx 348). The contrast in register between these parts and the framing prose is itself a signal of mixed authorship.
- **Hedging stacks.** idx 44 "may influence ... in different ways"; Chapter 1.8.7 "Researchers may extend ... conducting longitudinal ..." and Chapter 2.5 gap paragraphs repeat "limited", "relatively few", "comparatively scarce".

### Where manual judgement differs from the heuristic

- The script gives Chapter 2 and Chapter 3 low means (about 11 to 13) because most paragraphs contain citations, numbers and dense named studies, which count as concrete specifics. Manual reading places the framing paragraphs of those chapters (2.1, 2.2, 2.4 synthesis, 2.5 critical analysis, gaps, 2.6, 3.1) clearly higher.
- Per-study summaries in 2.3 and 2.4 (Indian) score low (below 10) on the script, yet the repeated three-part template and evaluative closers justify a mid manual estimate (30 to 35%).
- Objectives, hypotheses, definitions lists, inclusion/exclusion lists and the sample-size facts score near zero and are also rated low manually (15 to 30%): wording is plain, specific and partly inconsistent, which suggests author drafting.

## 7. Limitations

- No tool can reliably separate AI from human prose. These figures are subjective estimates, not detector output, and carry a wide uncertainty (about plus or minus 10 percentage points overall, more per section).
- Academic writing, especially formulaic literature reviews written by humans or with grammar-assist tools, naturally contains triads, connectives and generic openers.
- The heuristic counts surface signals only. It cannot verify factual accuracy or authorship and gives no credit for author-specific content beyond numbers and citations.
- Short paragraphs (under 12 words), headings, captions and the table were not scored. Figure images were not analysed.
- The estimate describes style, not misconduct. It should not be used as evidence of how the text was produced.
