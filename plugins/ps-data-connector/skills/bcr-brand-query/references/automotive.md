# Automotive brand-query profile

Use this profile for carmakers and automotive projects. The shared query standard and QA method apply. Check the user's brand register and project decisions before adopting these defaults.

| Decision | Automotive starting point |
|---|---|
| Product scope | Current lineup and upcoming vehicles, with recent models from roughly MY 2016 onward when the project tracks them. Older models are legacy. Confirm the market and cutoff. |
| Category scope | One child per current on-sale nameplate. Fold drivetrain, trim, and performance editions into their parent unless tracked separately. Verify the lineup by market. |
| Core | Products and ownership, recalls, reliability, dealer and service experience, pricing, market share, and corporate news about the brand. Theft trends can be core. |
| Peripheral | Motorsport and sponsorship, individual crash or theft stories, dealer promotion with no vehicle content, heritage, merchandise, and passing brand mentions. Collect them and apply soft filters when requested. |
| Owned | Corporate, nameplate, and official market accounts, including authorized national distributors and importers. Exclude independent dealers, fan pages, media, venues, and sponsored teams from the owned register. Confirm treatment of works teams, foundations, and affiliates. |
| Sources | Verify owner forums, brand or model subreddits and dealer-review sources. A subreddit named for a model can be a place community, as with r/Tacoma. |

## Construct and test the automotive clauses

- Maintain broad driving and vehicle vocabulary for the net, a narrow block of unambiguous car terminology for ambiguous names, a corporate block for factory or leadership news, and a sponsorship/motorsport block. Build a version for each language. Keep the name being qualified out of each block.
- Distinctive nameplates can go standalone after a count and sample. Treat Escape, Transit, Edge, and similar words as brand-qualified even beside generic car words. Number-only models need a close ordered brand phrase. For short model codes, require strong evidence such as a code plus number, a brand-specific trim, or a qualifying brand term. Test competing vehicles, tech names, units, file types, and URL fragments.
- Test place-name models with narrow car terms or trims and place guards. Coverage such as Tacoma city news or the Telluride Film Festival can slip through. A bare `Telluride` in an exclusion's rescue can undo the namesake exclusion.
- Test industry-language collisions. Examples from the source studies include `MINI` as an adjective despite casing, `ProCeed` as “proceed,” `ModelS` as “models,” `C-HR` in weather notation, and Spanish `tren` as a vehicle assembly as well as a train. Inspect Kia for greeting and acronym noise, and Hyundai for namesake companies or licensed products in local markets.
- Test launch titles, generation and trim qualifiers, ownership phrases, official account replies, review sites, and retailer patterns such as “Brand of Town” and “Town Brand.” Sample rival-brand lists because BCR ignores punctuation. Avoid broad catch-all rescue clauses.
- Check site and link values for tokenization leaks. A prior MINI query matched “mini in” from `mini.in`, and filtering the net with the same value did not reproduce the leak. Verify through live-query coverage and uncovered rows.
- Treat sponsored properties as brand-relevant soft content when appropriate. Use tight team, player, and competition context for ambiguous brand words in those mentions.

The underlying method was exercised on nine car brands in English, with Spanish runs for seven. Treat those as observed patterns and verify them on the current project, language, and data access.
