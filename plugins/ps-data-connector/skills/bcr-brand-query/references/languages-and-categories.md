# Languages and BCR Categories

## Add a language

1. Keep a single brand query with the full intended `languages` list. Prepare a matching per-language QA net and, when authorized, a sandbox language-only test copy. Explicitly verify that the copy is unsampled before using it for stored presence tests.
2. Rediscover local model names, spelling and diacritic variants, use or ownership phrases, regional owned accounts and websites, and namesakes. Run R1 on the language's no-context slice. Check every unscoped term or grouping, including old short codes, local product names that are common words, and domains. Inspect examples of both accepted and rejected candidates.
3. Put language-specific context, local phrases and exclusions under `[04.LL]`, `[10.LL]` and `[12.LL]`. Keep language-neutral official names and verified globally scoped terms unscoped. Pair `language:ll` with terms.
4. Validate the full Boolean with the intended settings. Check a pre-build sample of about 60 posts where possible. When requested, preview and save the new Boolean and widened language scope together via `bcr_edit_query`. Recheck fill percentage and sampling after backfill.
5. Run net acceptance and R&R per language. Exclude records whose text is in a different language from that being scored, regardless of BCR's label. Keep the language net for repeatable comparisons. Get authorization before removing temporary test queries.

## Soft filters

Use BCR Categories to make relevant but optional content filterable. A project-wide category needs brand-agnostic rules. Typical children include job ads, resale, giveaways, sponsorship or events, wires, and seller tag stuffing. Treat reach tags and engagement bait as useful proxies when looking for low-information posts. A hashtag wall is neither a reliable hard exclusion nor a reliable low-text detector.

## Product categories

- Prefer one category per brand with one child per in-scope product. Apply it only to the intended saved query with `query_ids`. Decide whether variants roll up to the product. Use `multiple=true` when a post can genuinely discuss several products, and guard overlapping names such as a base model and its “Cross” variant.
- Use distinctive names and verified hashtags, case or strong qualifiers for codes, and brand, trim, or narrow sector guards for common words and places. Check aliases in each language.
- List existing categories first. Build and validate each proposed rule, count it in the intended scope, and inspect matched posts for term and URL collisions. Request `bcr_get_guide` topic `taxonomy` for the current rule shape. Prefer targeted child operations such as `add_children` or `set_child_rules` to a full replacement when applicable.
- When the user requests creation or editing, preview the exact category change and confirm the write. Set backfill behavior explicitly. Use `bcr_backfill_rules` for a separately requested or failed backfill, then compare scoped tagged counts using child IDs with each rule's counts, once jobs finish. The source method uses about 99% agreement as a diagnostic target. Investigate mismatches and test for out-of-scope tagging.
