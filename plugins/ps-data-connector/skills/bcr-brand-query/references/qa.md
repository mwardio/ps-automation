# Relevance and Recall QA

Use one fixed, closed window per comparison. Match the project and query IDs, source IDs, language, timezone and retweet handling. Check query fill and sampling. Record settings, IDs and Boolean versions alongside counts and reviewed labels.

## Build and accept the QA net

- The net is a deliberately wide, active sandbox query. One per brand and one per added language. Match the candidate's start date, sources, language and retweet policy. Run the connector's authorized draft and activation workflow.
- Include the candidate's exact include group as [N0] and update it when the candidate changes. Add [N1] brand words, enumerated compounds, handles and hashtags; [N2] distinctive products; [N3] ambiguous products with broad and narrow context, years or versions; [N4] product hashtags; [N5] product titles; [N6] owned sources; [N7] communities; [N8] explicit brand and product `title:(…)` clauses. For an everyday brand word, keep a contextual guard and disclose that context-free talk is outside the net. Keep the net broad across sources.
- Where the Boolean fits, count the net's discovery layers [N1]–[N8] on the active brand query. Divide by the same live total. The source method uses **≥ 97%** coverage and takes the matching count as `kept`. If a narrower filter is used, identify it as a lower bound and investigate any shortfall. Rerun after refill and after each material change; measure per language for multilingual work.
- The saved query and mention search filter can disagree: use explicit title clauses in the net, strata and candidate filters; X reply and quote parent content can still evade the search filter. Inspect uncovered rows to distinguish net gaps, search behavior and live-query noise. The net is an approximation to the coverage universe.
- A sampled query can support a coverage **rate** when numerator and denominator use the same underlying sample and scope. A post's absence from sampled storage does not establish exclusion. Use the candidate Boolean to assess membership instead, log indeterminate cases, and report the limitation. Use full paging and stable post identifiers for stored presence checks in a verified unsampled query.

## Draw the samples

1. Draw separately from the active candidate and the missed strata. Use n≈200 for iteration. For sign-off, take at least 400 candidate draws and 400 missed draws in total. Record frames, reproducible ordering or seed where available, and the realized draws. Avoid first-page, reach, recency, and readability bias.
2. Define mutually exclusive strata in order and subtract all earlier strata. Start with sector and brand sources (T), then brand body/title (S1), brand hashtag/handle (S2), product hashtags (S3), product plus context, split distinctive vs ambiguous if useful (S4), and product titles (S5). Count the population in each stratum. Keep the net wide and report any unstratified remainder.
3. For each missed stratum, search the net for that stratum AND NOT the candidate's include group (x-strata). This omits losses due solely to exclusions; measure those separately if possible and disclose the limitation. Check title-only and quoted/parent matches explicitly. When a filter is too long, use a shorter subset and check every draw for membership. If using skip-corrected sizes, multiply the initial count by one minus the measured membership skip share, keep a per-draw record and label Recall intervals as conditional on those size estimates.
4. If a large stratum has only one or a few relevant draws, increase the sample before changing a rule. Aim for at least ten relevant draws in high-impact sparse strata when feasible. An unscored nonempty stratum, materially overlapping strata, or missing representative data blocks formal sign-off.
5. Retain the identifiers, text or evidence that was available, reason for each label, and results. The connector can read and page data, and supports `order_by="md5"` where available. If reproducible sampling or reliable membership cannot be achieved with the connector's results, obtain a suitable approved export/helper or report exploratory findings.

## Labels

Before calling a row irrelevant or unverifiable, inspect its full accessible text and relevant title, including normalization of stylized text. Use reviewed row-level labels; the scoring script only handles aggregates. Review all irrelevant/excluded rows and about 20 random relevant rows with the user or reviewer for calibration, particularly on a transfer test.

| Bucket | Meaning |
|---|---|
| Core | Products, use, ownership, service or retail experience, pricing, comparisons, reputation and the brand's business. Apply the project profile. |
| Peripheral | Brand-relevant mentions such as sponsorship, heritage, brand lists, off-topic discussion in brand communities, and other soft-filter topics. |
| Legacy | About a product outside the tracked cutoff. Relevant for the collected sample; neutral for the missed relevant numerator under this method. |
| Irrelevant | Determinably about another meaning or unrelated spam. A legitimate plain-text passing brand mention still counts as relevant. |
| Excluded | Insufficient text, licensed/restricted or unverifiable material, low-text Instagram (≤12 caption words after removing hashtags, handles, URLs and emoji), or text outside the language being scored. Track exclusion reasons separately. Extend the low-text rule to comparable platforms only as agreed and record it. |

## Score and report

- Relevance = (collected core + peripheral + legacy) / determinate collected labels. Give a 95% Wilson interval.
- Broad Recall = estimated relevant kept / (estimated relevant kept + weighted missed relevant). Estimated relevant kept = `kept × Relevance`. In each missed stratum estimate relevant misses as size × (core + peripheral) / determinate draws. Legacy stays in the determinate denominator and contributes zero relevant misses.
- Core Recall uses `kept × (collected core / determinate collected)` and size × (core / determinate missed draws) in each stratum. For per-language scoring the source method allows the corresponding live-language total as the found basis. Record which basis was applied and use the identical basis across compared versions.
- Use a 95% independent bootstrap within the collected sample and each stratum for Recall. It holds frame sizes and `kept` fixed. A stratum with zero observed misses contributes zero to every replicate, so the upper interval may be optimistic. Disclose sparse strata, exclusions, non-comparable net widths, methodology changes, unstratified rows, and title/X/sampling effects.
- Formal sign-off uses the selected Recall gate and Relevance strictly above 95%, based on point estimates. Report both Recall metrics with intervals, frame and sample sizes, scope and caveats. A zero denominator means the metric is unavailable.

### Packaged scorer

Run on reviewed counts. Include all five bucket keys in every label set, including zeros. Use `coverage` as a fraction from 0 to 1 and `recall_gate` as `core`, `broad` or `null`. Set `qa_verified` to true only after the window, net, sampling, exclusions and membership checks above are satisfied. Use `size` for the effective missed population count, including a documented noninteger skip adjustment where required.

```sh
python3 scripts/score_qa.py qa-counts.json
```

```json
{
  "kept": 10000,
  "coverage": 0.98,
  "recall_gate": "core",
  "qa_verified": false,
  "live": {"core": 320, "peripheral": 60, "legacy": 8, "irrelevant": 10, "excluded": 2},
  "missed": [
    {"name": "T", "size": 800, "labels": {"core": 4, "peripheral": 6, "legacy": 1, "irrelevant": 178, "excluded": 11}},
    {"name": "S1", "size": 2000, "labels": {"core": 5, "peripheral": 8, "legacy": 2, "irrelevant": 179, "excluded": 6}}
  ]
}
```

Run from the skill folder or use the resolved script path. The scorer does no network calls or labelling. Supply aligned counts and records yourself. Treat the scorer's gate outcome as applying only to the specified input and review status.

## Refine and compare versions

- Attribute noise to the rule that collects it. Estimate each rule's exclusive contribution. For a proposed rescue, sample roughly 15–40 genuinely new posts after accounting for existing includes, hard exclusions and stored/Boolean membership as applicable. The source test uses roughly 85% relevance. For hard exclusions, sample what they remove and aim for at least 19 of 20 removals to be noise. Guard legitimate brand mentions.
- Rebuild from a fixed prior version and compare on the same net and window before any active edit. Apply an authorized write, read back the Boolean, then synchronize [N0] and the authorized test copies. Version the source and keep the comparison auditable.
- Keep a human-written original read-only. If authorized, compare a scope-matched sandbox copy. Use both / candidate-only / comparison-only / neither cells on the same net. Sample both live query frames, unique cells and shared misses; reconcile estimated relevant totals. Give estimates with intervals and explain which rules drove the difference. Use a paired/shared-frame bootstrap for a difference if the design calls for it. The packaged scorer returns per-query metrics only.
