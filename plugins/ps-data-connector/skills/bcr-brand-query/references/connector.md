# PS Data Connector

Use the current tool schema for each call. Read `bcr_get_guide` topics `search-syntax`, `query-building`, `mentions`, `filters`, `requests`, or `taxonomy` as needed. A workflow or guide describes the operation. The available tool schema defines accepted arguments.

| Task | Connector workflow |
|---|---|
| Resolve scope | Use `bcr_list_projects`, `bcr_browse_project`, and `bcr_list_queries` with the project ID. Include `states=["draft"]` when locating drafts. Verify standard and custom sources with `bcr_list_content_sources`. |
| Read or back up | Call `bcr_get_query` with `full=true` for the current Boolean, settings and available fill/sampling fields. Record the project's ID and save the response to the chosen work area. Check for a change just before writing. |
| Compose | Use `bcr_compose_query` for focused terms or candidate blocks. Assemble the final numbered Boolean from the query standard. The composer has its own layout and treats subject handles as a special branch. Check that the compiled result expresses the intended grouping, domain scope, and exclusions. |
| Validate | Call `bcr_validate_query` with `search` set to the exact production Boolean. Use the intended project, languages and source settings. Fix issues and revalidate. |
| Explore | Use `bcr_preview_query` when its current schema and connection support it. Treat previews as spot checks. Use the tool's confirmation flow if required and respect the live result's window and sampling notes. |
| Count and read | Use `bcr_count_mentions` and `bcr_get_mentions` on a named active saved query. Keep project, query, search, dates, timezone, languages, sources, and retweet handling aligned. `end_date` is exclusive. Set both bounds explicitly for QA. |
| Save or update | Use `bcr_create_query` with `state="draft"` or `bcr_edit_query` for authorized changes. Send `as_written=true` with the exact Boolean to preserve the numbered format. Provide `languages` and source settings on creation. Keep descriptions within 512 characters. Compare the preview to the requested change and pass the returned `confirmation_token` for the approved write. Read back and compare the Boolean and settings. |
| Activate / refill | Once authorized, use `bcr_edit_query` with `state="active"` and its confirmation flow. Activation starts collection and uses a query slot. An active Boolean edit can replace previously collected mentions and restart the backfill. Check fill and sampling before running QA. |
| Add segmentation | Use `bcr_list_categories`, `bcr_get_category`, `bcr_create_category` or `bcr_edit_category`, then verify counts after a requested backfill. See [languages and categories](languages-and-categories.md). |

## Evidence and paging

- For an exploratory random sample, choose `order_by="md5"` and manageable batches (up to 100 per the mentions guide). Read the complete returned batch, using `raw_ref` and `bcr_read_result` if needed. Preserve the realized sample and the scope used to draw it. For more rows use distinct pages or the supplied continuation cursor of the same request and deduplicate. Repeating a first page provides no new draws.
- Request enough text to assess relevance. Use `fulltext=true` where helpful and request verified raw fields through `fields` as needed. News, LinkedIn and X may restrict text. Mark rows with insufficient evidence unverifiable. Use `resourceId` and query ID for within-query identity, and confirm the same underlying post when comparing across queries (for example with a stable source post ID). Never match by date alone.
- Inspect the returned request, window, restrictions, warnings, and completeness. Count calls and mention calls can have different retweet defaults. Set `exclude_retweets` explicitly and record the population being scored.
- Respect the rate limit and resume hints. Record interruption and continuation state. Never request, print, or expose credentials, and avoid sharing raw error payloads or identity responses. The hosted connector's OAuth identity comes from the selected ChatGPT connection. Leave `account` unset for ordinary connected logins.

## When tooling or access is limited

- The numbered layout can be assembled in a local text file; the original Mac builder and samplers are not required for drafting or semantic review. The skill ships an offline scorer, not a producer of production samples. Automated frame collection, deterministic randomized frame draws and large-scale Boolean membership checks require a suitable approved helper, an accessible data export, or an equivalent verifiable procedure.
- If the connector cannot validate or read the needed data, return the draft or the QA work supported by available evidence and identify the blocked step. Skip saved writes on that route unless the user explicitly authorizes a supported alternative with equivalent readback and validation.
- If preview and search-filter matching differ from saved-query behavior, favor the saved-query checks with matched scope. A valid Boolean and a preview do not establish Recall or qualify as a sign-off.
