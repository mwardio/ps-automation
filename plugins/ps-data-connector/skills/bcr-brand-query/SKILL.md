---
name: bcr-brand-query
description: "Build, revise, validate, QA or compare a Brandwatch Consumer Research (BCR) brand-monitoring query with the PS Data Connector: one saved query per brand on query standard v0.6, with Relevance and Core/Broad Recall scoring, multilingual expansions, owned-account coverage and rule-based categories. Use ONLY when the user names this skill (bcr-brand-query) or specifically asks for help building a \"brand query\". Not for other query requests: those use the connector's own query workflow (bcr_compose_query)."
metadata:
  version: "0.7.0"
---

# BCR brand query

Build one saved query per brand using query standard v0.6. Use this workflow for ongoing tracking and structured QA. For a quick ad hoc search or a report from existing query data, use the connector's corresponding workflow.

## Load the relevant references

- [Query standard](references/query-standard.md) for the industry profile, the numbered Boolean structure, construction rules, and regression checks.
- [Automotive](references/automotive.md) when tracking a carmaker, vehicle brand, or automotive project. Use it as a starting profile, then apply the project's scope decisions. This method has been exercised in automotive in English and Spanish. Treat the first brand in any other industry as a transfer test.
- [PS Data Connector](references/connector.md) for tool parameters, paging, backups, saving, and capability limits.
- [Relevance and Recall QA](references/qa.md) for net coverage, sampling, labels, scoring, and sign-off. The packaged scorer computes statistics from reviewed labels and verified counts.
- [Languages and categories](references/languages-and-categories.md) when adding a language or designing a BCR Category.

## Defaults

- Capture core brand conversation and legitimate peripheral mentions. Keep soft filters such as sponsorship, retail listings, and job ads available as categories. Hard-exclude clear namesakes and unrelated junk. Keep Owned and Earned and track owned posts by network.
- End the saved Boolean with `NOT engagementType:RETWEET` unless the user asks to include retweets. Omit `entityId:`. Default to English if the project and user have given no language. Set BCR's language configuration explicitly and use language-scoped clauses where needed.
- Prioritize improving Core Recall. Keep legacy products neutral for recall rescue under the project cutoff. Target Relevance and Recall strictly above 95%. Report Core and Broad Recall, and use the project's sign-off gate. If no gate is set, report both, state the proposed Core gate, and leave formal sign-off pending. Formal sign-off needs the documented 400 + 400 QA check.
- Use approved read-only research and user-reviewed QA labels. Apply Boolean rules and rule-based categories to collection. Get approval before using image or logo matching.

## Workflow

1. **Scope.** Confirm the brand, industry, destination and sandbox projects if needed, source scope, languages, and collection or QA dates. Resolve IDs with PS Data Connector. Read available project documentation and the current query before editing. For a new industry, establish its product scope, ambiguity patterns, owned boundaries, and core/peripheral definitions. Verify products, aliases, and owned accounts against authoritative sources and BCR rows.
2. **Draft.** Start from the best available seed and preserve the numbered structure. Remove unsafe bare ambiguous terms, open short-prefix wildcards, `entityId:`, and query-wide soft exclusions. Enumerate distinctive products and qualify common words, codes, and titles. Use a QA net before building or revising a production-grade query when the user has authorized sandbox work. For a draft-only request, use the net if one is already available and give the draft and its validation status.
3. **Test.** Validate the exact Boolean and its intended filter settings. Size standalone terms and each include block, test the no-context bare-brand slice, and check namesake exclusions for lost brand posts. Inspect random mentions on a closed window when data is available. State whether counts came from a preview, net, or active query.
4. **Save when requested.** Use the connector's preview and confirmation-token flow. Create a draft first. Request approval for activation or an active Boolean change when its collection or backfill consequences were not already authorized. Snapshot the full prior query, use the intended project and query IDs, and read back after every confirmed write. Preserve the human-written original in head-to-head comparisons by using a sandbox copy.
5. **Measure and improve.** Match live query and net dates, sources, language and retweet policy. Wait for fill, check BCR sampling, and verify net coverage before measuring Recall. Group false positives and misses by rule, test representative candidates, and rebuild from a fixed version. Keep a dated record of Boolean versions, queries, filters, samples, changes, and results. Stop after the requested check and report the scores, confidence intervals, caveats, and verdict.
