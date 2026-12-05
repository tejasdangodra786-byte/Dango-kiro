# Thesis Part - 1: Comparison and Quality Check Report

> **IMPORTANT DISCLAIMER.** Every AI-likelihood percentage in this report, for the original and for the revised text, is an **ESTIMATE** produced inside this session by a transparent heuristic script plus a manual re-reading. It is **NOT a verified AI-detector score**. No external AI-detection tool or service was used. The revised estimate is a judgement of the same kind as the original one, so it is no more certain than the first. No detector can be guaranteed to agree with these figures, and different detectors may score the same text quite differently.

Files compared: `Thesis Part - 1.docx` (original, unmodified) and `Thesis Part - 1 (Revised).docx` (revised). The earlier report `Thesis Part - 1 - AI Content Analysis Report` describes the original in detail.

## 1. Overall before and after

| Measure | Original | Revised | Change |
|---|---|---|---|
| **Blended estimate (approx. % AI-like)** | **about 39%** (range 29% to 49%) | **about 32%** (range 22% to 42%) | about 7 points lower |
| Manual re-read estimate (word-weighted) | 43% | 36% | 7 points |
| Heuristic mean (0-100, word-weighted by section) | 14.0 | 10.7 | 3.3 |
| Scored paragraphs Low / Moderate / High | 465 / 55 / 7 | 493 / 34 / 0 | |

Method (identical for both versions): blended estimate = 70% manual estimate + 30% of min(100, heuristic mean x 2), computed per numbered section and word-weighted into chapter and overall figures. The heuristic is `work/ai_score.py`, run unchanged on both files. Bands: Low below 30, Moderate 30 to 54, High 55 and above for section estimates; Low below 25, Moderate 25 to 44, High 45 and above for paragraphs.

How the revised manual figures were set: the revised text was re-read section by section (all chapters, with close reading of the opening, a middle paragraph and the closing of each section, plus every paragraph the script still flagged). The revision removed stock openers ("In recent years", "increasingly recognized"), many sentence-initial connectives and "not only ... but also" frames, and varied sentence length. It did not change the order of ideas, the section skeletons, the repeated study-summary template or the vocabulary of the source ("multidimensional", "evidence-based", "robust", "comprehensive"), because the instruction was to preserve meaning, structure and headings. The manual estimates were therefore lowered by about 4 to 12 points for heavily edited framing sections, 3 to 4 points for lightly edited sections, and left unchanged for objectives and hypotheses, which were kept verbatim. The revised text still carries many AI-like structural traits and should not be presented as free of them.

## 2. Chapter-wise before and after

| Chapter | Original heuristic | Revised heuristic | Original blended | Revised blended | Band (revised) |
|---|---|---|---|---|---|
| Chapter 1: Introduction | 18.2 | 14.5 | 45% | **37%** | Moderate |
| Chapter 2: Review of Literature | 13.3 | 10.1 | 38% | **32%** | Moderate |
| Chapter 3: Methodology | 11.2 | 7.6 | 30% | **25%** | Low |
| **Whole document** | 14.0 | 10.7 | 39% | **32%** | Moderate |

## 3. Section-wise before and after

| Section (heading paragraph index) | Words | Orig. heuristic | Rev. heuristic | Orig. manual | Rev. manual | Orig. blended | Rev. blended | Band (rev.) |
|---|---|---|---|---|---|---|---|---|
| 1.1 Background of the Study (idx 2) | 2,032 | 27.0 | 21.8 | 70% | 58% | 65% | 54% | Moderate |
| 1.2 Need and Rationale of the Study (idx 32) | 606 | 19.6 | 17.1 | 60% | 50% | 54% | 45% | Moderate |
| 1.3 Statement of the Problem (idx 42) | 410 | 14.2 | 13.3 | 55% | 45% | 47% | 39% | Moderate |
| 1.4 Objectives of the Study (idx 50) | 312 | 29.5 | 19.7 | 30% | 26% | 39% | 30% | Moderate |
| 1.5 Hypotheses of the Study (idx 59) | 652 | 13.5 | 11.0 | 25% | 22% | 26% | 22% | Low |
| 1.6 Operational Definitions (idx 82) | 619 | 7.2 | 6.6 | 20% | 18% | 18% | 17% | Low |
| 1.7 Scope and Delimitations of the Study (idx 123) | 58 | 8.0 | 3.0 | 25% | 22% | 22% | 17% | Low |
| 1.7.1 Scope of the Study (idx 126) | 127 | 2.5 | 1.1 | 20% | 18% | 15% | 13% | Low |
| 1.7.2 Delimitations of the Study (idx 135) | 239 | 3.2 | 1.5 | 20% | 18% | 16% | 13% | Low |
| 1.8 Significance of the Study (idx 149) | 64 | 16.0 | 3.0 | 55% | 45% | 48% | 33% | Moderate |
| 1.8.1 Theoretical Significance (idx 152) | 70 | 26.0 | 19.0 | 55% | 45% | 54% | 43% | Moderate |
| 1.8.2 Methodological Significance (idx 155) | 60 | 8.0 | 7.0 | 45% | 38% | 36% | 31% | Moderate |
| 1.8.3 Clinical and Counselling Significance (idx 158) | 62 | 16.0 | 10.0 | 50% | 42% | 45% | 35% | Moderate |
| 1.8.4 Educational Significance (idx 160) | 54 | 10.0 | 3.0 | 50% | 42% | 41% | 31% | Moderate |
| 1.8.5 Societal Significance (idx 163) | 57 | 8.0 | 6.0 | 50% | 42% | 40% | 33% | Moderate |
| 1.8.6 Policy Significance (idx 166) | 48 | 10.0 | 10.0 | 50% | 42% | 41% | 35% | Moderate |
| 1.8.7 Significance for Future Research (idx 169) | 125 | 24.5 | 19.7 | 60% | 50% | 57% | 47% | Moderate |
| 1.9 Organization of the Thesis (idx 175) | 336 | 7.5 | 7.2 | 45% | 38% | 36% | 31% | Moderate |
| 2.1 Introduction (idx 256) | 562 | 20.6 | 15.7 | 70% | 58% | 61% | 50% | Moderate |
| 2.2 Conceptual and Theoretical Background (idx 269) | 390 | 23.7 | 17.6 | 65% | 55% | 60% | 49% | Moderate |
| 2.2.1 Concept of Depression (idx 276) | 783 | 24.0 | 16.9 | 65% | 55% | 60% | 49% | Moderate |
| 2.2.2 Concept of Generalized Anxiety Disorder (idx 290) | 756 | 21.2 | 19.2 | 62% | 52% | 56% | 48% | Moderate |
| 2.2.3 Cognitive Behavioral Theory (idx 303) | 727 | 22.6 | 17.1 | 60% | 50% | 56% | 45% | Moderate |
| 2.3 Introduction (idx 322) | 7,495 | 9.3 | 6.4 | 35% | 30% | 30% | 25% | Low |
| 2.4 Synthesis of International Literature (idx 531) | 826 | 25.5 | 23.0 | 70% | 58% | 64% | 54% | Moderate |
| 2.5 Critical Analysis of Reviewed Literature (idx 542) | 940 | 19.9 | 16.1 | 65% | 55% | 57% | 48% | Moderate |
| 2.4 Introduction (idx 558) | 6,064 | 8.7 | 7.0 | 30% | 26% | 26% | 22% | Low |
| 2.5 Research Gaps Identified from the Review of Literature (idx 760) | 687 | 25.1 | 18.4 | 65% | 55% | 61% | 50% | Moderate |
| 2.6 Chapter Summary (idx 787) | 502 | 22.3 | 17.6 | 70% | 58% | 62% | 51% | Moderate |
| 3.1 Introduction (idx 822) | 589 | 33.2 | 22.0 | 70% | 58% | 69% | 54% | Moderate |
| 3.2 Aim of the Study (idx 831) | 214 | 15.2 | 11.4 | 50% | 42% | 44% | 36% | Moderate |
| 3.3 Objectives of the Study (idx 836) | 122 | 7.0 | 1.7 | 20% | 20% | 18% | 15% | Low |
| 3.4 Hypotheses of the Study (idx 843) | 302 | 3.1 | 3.0 | 15% | 15% | 12% | 12% | Low |
| 3.5 Research Design (idx 863) | 412 | 11.0 | 9.3 | 40% | 34% | 35% | 29% | Low |
| 3.6 Sampling (idx 884) | 175 | 16.9 | 13.6 | 45% | 38% | 42% | 35% | Moderate |
| 3.6.1 Population of the Study (idx 890) | 254 | 5.3 | 3.8 | 25% | 22% | 21% | 18% | Low |
| 3.6.2 Sample (idx 896) | 377 | 7.5 | 5.8 | 20% | 18% | 18% | 16% | Low |
| 3.6.3 Sampling Technique (idx 917) | 288 | 5.7 | 2.5 | 25% | 22% | 21% | 17% | Low |
| 3.6.4 Inclusion Criteria (idx 925) | 464 | 3.1 | 1.8 | 20% | 18% | 16% | 14% | Low |
| 3.6.5 Exclusion Criteria (idx 936) | 364 | 5.6 | 3.1 | 20% | 18% | 17% | 14% | Low |
| 3.6.6 Rationale for Sample Size (idx 945) | 169 | 2.0 | 2.0 | 30% | 26% | 22% | 19% | Low |

Chapter 2 reuses the numbers 2.3, 2.4 and 2.5 for two different headings each. They are listed separately here by paragraph index.

## 4. Largest paragraph-level reductions

| Para idx | Opening words | Original score | Revised score | Drop |
|---|---|---|---|---|
| 332 | The review of international studies provides a critical foundation ... | 39 | 6 | 33 |
| 258 | A thorough review matters especially in psychology, where phenomena ... | 46 | 17 | 29 |
| 6 | Higher education institutions have come to accept that academic ... | 57 | 34 | 23 |
| 310 | The theory also identifies a number of cognitive distortions ... | 25 | 3 | 22 |
| 823 | Research methodology is the scientific framework that guides how ... | 45 | 24 | 21 |
| 761 | A review of the international and Indian literature shows ... | 30 | 12 | 18 |
| 282 | The physiological manifestations of depression include fatigue, sleep disturbances, ... | 38 | 20 | 18 |
| 21 | In higher education settings, CBT does more than reduce ... | 30 | 12 | 18 |
| 767 | The reviewed literature indicates that students in different academic ... | 42 | 25 | 17 |
| 57 | These objectives are intended to assess the role and ... | 53 | 36 | 17 |
| 355 | The study is methodologically notable for bringing heterogeneous delivery ... | 35 | 19 | 16 |
| 314 | The present study adopts Cognitive Behavioral Theory as its ... | 35 | 19 | 16 |
| 535 | International literature also highlights engagement, adherence, and user experience ... | 40 | 26 | 14 |
| 334 | Watkins et al. (2025) studied how therapist involvement affects ... | 25 | 11 | 14 |
| 272 | Of the psychological approaches proposed to explain emotional disorders, ... | 30 | 16 | 14 |

## 5. Paragraphs still Moderate or High after revision

34 of 527 scored paragraphs remain Moderate (none High); the original had 55 Moderate and 7 High. All remaining ones are Moderate because of structure that the preserve-meaning rule kept: long "X, Y, and Z" series of domain terms (for example the symptom lists and the significance statements), near-uniform sentence length in short paragraphs, a few unchanged stock words (multifaceted, holistic, evidence-based, robust, substantial), and paragraphs with no number or citation.

| Para idx | Words | Opening words | Score | Reasons |
|---|---|---|---|---|
| 4 | 97 | The move into higher education is one of ... | 36 | stock phrases: foster; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.06); no concrete specifics (no number or citation) |
| 6 | 94 | Higher education institutions have come to accept that ... | 34 | stock phrases: holistic; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.15); no concrete specifics (no number or citation) |
| 10 | 88 | Depression is a multifaceted psychological disorder marked by ... | 33 | stock phrases: multifaceted; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.32); no concrete specifics (no number or citation) |
| 11 | 86 | Generalized Anxiety Disorder, by contrast, is characterized mainly ... | 29 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.08); no concrete specifics (no number or citation) |
| 14 | 80 | Medical students are often exposed to demanding academic ... | 27 | 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26); no concrete specifics (no number or citation) |
| 20 | 84 | CBT is a structured, collaborative, and goal-oriented therapy ... | 25 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.22); no concrete specifics (no number or citation) |
| 22 | 89 | International literature gives substantial evidence for the effectiveness ... | 29 | stock phrases: substantial; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.13); no concrete specifics (no number or citation) |
| 23 | 91 | Previous research has also tended to treat depression ... | 26 | 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.08); no concrete specifics (no number or citation) |
| 33 | 79 | Depression and generalized anxiety disorder are becoming more ... | 31 | stock phrases: evidence-based; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.27); no concrete specifics (no number or citation) |
| 43 | 82 | Mental health problems among university students are a ... | 26 | stock phrases: a growing concern, evidence-based; 2 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 51 | 100 | Clearly defined objectives give an inquiry its structure ... | 25 | stock phrases: comprehensive; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.27); no concrete specifics (no number or citation) |
| 57 | 86 | These objectives are intended to assess the role ... | 36 | stock phrases: ensures that, evidence-based; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.10); no concrete specifics (no number or citation) |
| 79 | 134 | Stream-wise hypotheses make it possible to identify differing ... | 25 | stock phrases: emphasize the, tailored; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.30) |
| 277 | 72 | Depression is one of the most prevalent and ... | 27 | 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26); no concrete specifics (no number or citation) |
| 278 | 63 | Psychologically, depression is understood as the outcome of ... | 25 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.24); no concrete specifics (no number or citation) |
| 286 | 84 | Several theoretical perspectives seek to explain how depression ... | 25 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.23); no concrete specifics (no number or citation) |
| 291 | 85 | Generalized Anxiety Disorder (GAD) is one of the ... | 26 | 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.32); no concrete specifics (no number or citation) |
| 301 | 119 | Among the evidence-based interventions for anxiety disorders, Cognitive ... | 41 | stock phrases: evidence-based, multidimensional; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26); no concrete specifics (no number or citation) |
| 304 | 84 | Cognitive Behavioral Theory (CBT Theory) is one of ... | 28 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.13); no concrete specifics (no number or citation) |
| 312 | 67 | Over several decades, Cognitive Behavioral Theory has gained ... | 25 | stock phrases: evidence-based; 4 formulaic 'X, Y, and Z' series; no concrete specifics (no number or citation) |
| 504 | 76 | Overall, CBT-based digital interventions produced meaningful reductions in ... | 30 | stacked connectives: Overall; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.19); no concrete specifics (no number or citation) |
| 533 | 95 | The rapid expansion of digital and internet-delivered CBT ... | 27 | stock phrases: substantial; 1 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.20); no concrete specifics (no number or citation) |
| 535 | 69 | International literature also highlights engagement, adherence, and user ... | 26 | 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.08); no concrete specifics (no number or citation) |
| 538 | 140 | Cross-cultural research shows that CBT remains effective across ... | 28 | 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.23); no concrete specifics (no number or citation) |
| 539 | 95 | Taken together, the synthesis of international literature supports ... | 30 | stock phrases: robust; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.30); no concrete specifics (no number or citation) |
| 546 | 80 | The rapid expansion of digital and internet-delivered CBT ... | 32 | stock phrases: comprehensive; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.10); no concrete specifics (no number or citation) |
| 554 | 65 | Taken together, the critical analysis of the reviewed ... | 28 | stock phrases: offers valuable; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.27); no concrete specifics (no number or citation) |
| 562 | 63 | Cognitive Behavioral Therapy is widely accepted internationally as ... | 26 | stock phrases: evidence-based; uniform sentence length (CV 0.09); no concrete specifics (no number or citation) |
| 623 | 126 | Deb, Strodl, and Sun (2023) conducted a multi-institutional ... | 35 | stock phrases: evidence-based, substantial; 4 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.26) |
| 734 | 95 | Deb, Strodl, and Sun (2019) conducted a large ... | 31 | stock phrases: substantial; 5 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.16) |
| 767 | 85 | The reviewed literature indicates that students in different ... | 25 | 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.23); no concrete specifics (no number or citation) |
| 789 | 100 | The international literature showed that Cognitive Behavioral Therapy ... | 33 | stock phrases: robust; 3 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.18); no concrete specifics (no number or citation) |
| 824 | 105 | Methodological rigor matters especially in psychological research, because ... | 26 | stock phrases: multidimensional; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.33); no concrete specifics (no number or citation) |
| 825 | 87 | The present investigation evaluates the effectiveness of Cognitive ... | 41 | stock phrases: a growing concern, evidence-based, increasingly recognized; 2 formulaic 'X, Y, and Z' series; uniform sentence length (CV 0.32); no concrete specifics (no number or citation) |

Kept on purpose and not rewritten:

- Research objectives (Chapter 1 idx 54 to 56 and Chapter 3 idx 838 to 841) and hypotheses (Chapter 1 idx 63 to 76 and Chapter 3 idx 847 to 861) are verbatim, including their original wording and grammar (for example "There is no significant differences"), because the instruction forbids altering objectives and hypotheses. They score Low and are not a source of AI-like signal.
- Paragraph idx 414 is an entirely bold fragment ("Hanani et al. (2022) conducted a randomized controlled trial examining the effectiveness") that continues in idx 415. It was left unchanged to preserve its formatting, and idx 415 was rewritten as its continuation.
- 6 paragraphs listed for rewriting came out identical to the original (idx 62, 109, 112, 128, 130, 138) because they were already plain and specific.
- Literature summaries in 2.3 and 2.4 keep the repeated "Author (year) studied ... Results showed ..." frame and the evaluative closing sentence, because those sentences carry the original interpretations. Several Indian studies also repeat near-identical summaries across years; that content was kept.

## 6. Kinds of edits made

490 paragraphs were changed and 6 rewrite entries returned the original text; the other paragraphs (headings, captions, blank spacers, the table, figures and unchanged fragments) were not touched. Edits were of these kinds:

- Removed generic openers and filler ("In recent years", "increasingly recognized", "It is important to note").
- Cut sentence-initial connectives (Furthermore, Moreover, Overall) where the link was already clear, and replaced some with plain alternatives (In summary, Taken together).
- Replaced "not only ... but also" and "serves as" frames with direct statements.
- Split overlong sentences and joined choppy ones to vary sentence length.
- Replaced inflated wording with plainer verbs (represents -> is, demonstrate -> show, substantial -> considerable).
- Fixed typographical errors (see Section 7.5) without changing meaning.

Selected before and after excerpts (the first sentences of each paragraph):

- Paragraph 6
  - Before: "In recent years, higher education institutions have increasingly acknowledged that academic success cannot be separated from psychological well-being. Students experiencing persistent emotional distress often demonstrate reduced concentration, impaired memory, decreased motivation, poor classroom engagement, absenteeism, and diminished academic performance. Beyond academic consequences, untreated psychological problems ..."
  - After: "Higher education institutions have come to accept that academic success cannot be separated from psychological well-being. Students who experience persistent emotional distress often show poorer concentration, impaired memory, lower motivation, weak classroom engagement, absenteeism, and declining academic performance. Untreated psychological problems can also damage interpersonal ..."
- Paragraph 7
  - Before: "Furthermore, the growing emphasis on student mental health reflects a broader shift in educational philosophy from knowledge acquisition alone toward the development of emotionally resilient, socially competent, and psychologically healthy individuals. This perspective aligns with contemporary educational frameworks that regard mental well-being as a prerequisite ..."
  - After: "This emphasis on student mental health also signals a wider shift in educational philosophy, from the acquisition of knowledge alone toward the development of emotionally resilient, socially competent, and psychologically healthy individuals. Contemporary educational frameworks treat mental well-being as a prerequisite for effective learning, innovation, ..."
- Paragraph 4
  - Before: "The transition into higher education represents one of the most significant developmental stages in the life course. Universities not only provide opportunities for academic advancement but also serve as environments in which young adults experience substantial psychological, social, and professional transformation. During this period, students ..."
  - After: "The move into higher education is one of the most significant developmental transitions in the life course. Universities offer academic advancement, and they are also settings in which young adults undergo considerable psychological, social, and professional change. Students must adjust to unfamiliar academic environments, learn ..."
- Paragraph 334
  - Before: "Watkins et al. (2025) investigated the impact of therapist involvement on the effectiveness of internet-delivered transdiagnostic cognitive behavioral therapy (iCBT) among university students presenting with symptoms of depression and anxiety. Using a randomized controlled trial design, participants were allocated to either guided or unguided CBT ..."
  - After: "Watkins et al. (2025) studied how therapist involvement affects the effectiveness of internet-delivered transdiagnostic cognitive behavioral therapy (iCBT) among university students with symptoms of depression and anxiety. In a randomized controlled trial, participants were assigned to guided or unguided CBT, which allowed a direct comparison ..."
- Paragraph 173
  - Before: "Overall, the present study is significant because it advances psychological knowledge, strengthens evidence-based counselling practice, supports educational planning, informs mental health policy, and promotes student well-being. By examining depression, generalized anxiety disorder, and the effectiveness of Cognitive Behavioral Therapy among medical, paramedical, and non-medical students, ..."
  - After: "In summary, the study advances psychological knowledge, strengthens evidence-based counselling practice, supports educational planning, informs mental health policy, and promotes student well-being. By examining depression, generalized anxiety disorder, and the effectiveness of Cognitive Behavioral Therapy among medical, paramedical, and non-medical students, it contributes both to ..."

## 7. Quality check

Results come from `work/qc_check.py` (all checks PASS) and from a separate recount with the same regular expressions for the figures below.

| Check | Result |
|---|---|
| Paragraph count | original 950, revised 950: PASS |
| Paragraphs changed / rewrite entries identical / untouched | 490 / 6 / 454 |
| Heading identity | 79 bold heading paragraphs (Chapter 1: 41, Chapter 2: 23, Chapter 3: 15); text identical to the original: PASS |
| Figures and media | drawings original 13, revised 13; media files original 13, revised 13; same file names: PASS |
| Table 3.1 | 5 rows x 4 columns, 20 cells; cell-by-cell match with the original: PASS |
| In-text citations (total) | original 225, revised 225 |
| In-text citations (unique) | original 118, revised 118; identical multiset: PASS |
| Per-paragraph citation match | 950 of 950 paragraphs match: PASS |
| Numbers and statistics | 344 number tokens (counts, percentages, years, DASS-21, n = values) checked in original paragraphs; missing in revised: 0: PASS |
| Empty paragraphs created | none: PASS |
| Formatting markers leaked into text | none: PASS |
| File integrity | `unzip -t` reports no errors (checked by build); opens with python-docx |

### 7.1 Word counts

| Chapter | Original words | Revised words | Change |
|---|---|---|---|
| Chapter 1 | 6,241 | 5,944 | -297 (-4.8%) |
| Chapter 2 | 19,864 | 19,138 | -726 (-3.7%) |
| Chapter 3 | 3,794 | 3,569 | -225 (-5.9%) |
| Total | 29,899 | 28,651 | -1,248 (-4.2%) |

### 7.2 Objectives, hypotheses, methodology and sample details

- Objectives, Chapter 1 (idx 54 to 56): identical to the original.
- Hypotheses, Chapter 1 (idx 63 to 76): identical to the original.
- Objectives, Chapter 3 (idx 838 to 841): identical to the original.
- Hypotheses, Chapter 3 (idx 847 to 861): identical to the original.
- Table 3.1 and its caption (idx 913 to 914 and table): identical to the original.
- Methodology and sample details (design, groups, sample sizes 600 and 180, n = 90 per group, 30/30/60 split, DASS-21, inclusion and exclusion criteria, intervention and analysis plan): wording of prose was revised, but every number and named instrument in each paragraph was verified to be present in the revised paragraph (0 missing tokens). No content, finding, interpretation or conclusion was added or removed.

### 7.3 References and citations

This file has no standalone reference list. The "References:" item at idx 208 describes the organisation of the thesis in Section 1.9, so the reference check is limited to in-text citations. All in-text citations (parenthetical and narrative) are identical in number, form and paragraph position to the original. No citation or reference was added, removed or invented.

### 7.4 Pre-existing issues left unchanged

- Chapter 2 heading numbers are duplicated: "2.3 Introduction" appears alongside the later "2.3" heading, and the numbers 2.4 and 2.5 are each used for two headings. Headings were preserved unchanged as instructed. The author may want to renumber them.
- The objectives and hypotheses carry original grammar slips and inconsistent capitalisation. They were not edited.
- Paragraph idx 414 is entirely bold, which looks like a formatting slip; it was left as is.
- Chapter 1 and Chapter 3 repeat the objectives and hypotheses, and several background statements recur across sections. Repetition was retained to preserve structure.

### 7.5 Typographical fixes made

Missing spaces and joined words were corrected, with no change in meaning: "contexts.Using" (idx 415), "resources.The" (idx 726), "environments.Importantly" (idx 734), "steppedcare", "longterm", "peersupport", "AImediated", "languageadaptive", "resiliencebuilding" and "intelligenc" (now "intelligence"). Stray tab characters at idx 535 and 538 were removed. A line break after "Interpretation" at idx 915 was preserved.

## 8. Limitations

- The revised figure is a self-assessment with the same method as the original. The manual component is a reader's judgement and carries about plus or minus 10 points of uncertainty overall, more per section.
- The heuristic counts surface signals only, and the revision removed many of exactly those signals. Part of the drop therefore reflects the script measuring what was edited, which is why the manual re-read carries 70% of the weight.
- External detectors use different models and thresholds. They may score the revised text higher or lower than this estimate, and no result can be guaranteed. Polished human prose is also sometimes flagged by detectors.
- The estimate describes style only. It does not establish how the text was produced. Authors should check the revised text against their own knowledge of the sources before submission.
