# Query standard v0.6

## Industry profile

A new industry needs a short profile before any query is written. Draft it from the brand's site, trade press and a look at the data, then confirm the judgement calls with the user. Save it as a project doc (e.g. `industry-profile.md`) and version it; every brand in that industry is built from it.

| # | Define | Why it matters | *(auto)* reference |
|---|---|---|---|
| P1 | **Users and use cases** | Sets what "relevant" and "core" mean | Marketing, product, research, comms at carmakers; analyse by model, drivetrain, use case, competitor |
| P2 | **Product unit and scope**: what counts as a product; which are tracked (current, recent, upcoming); the **legacy cutoff** | Decides the product register and what's neutral | Models; current line-up + MY 2016+ + upcoming; older models neutral |
| P3 | **Sector context blocks**: broad (sector nouns, parts, specs, use verbs), narrow (words that only appear when the brand word means the brand), corporate (plants, earnings, CEO in tight clauses), sponsorship/events. One set per language | Qualifies ambiguous brand words and product codes | Car/driving words; narrow car words NEAR/15; corporate NEAR/8 |
| P4 | **Sector sources**: brand communities, sector subreddits/forums, review sites, retailer reviews. **Check every product-named subreddit:** some are about a namesake | Big Recall block ([08]) and a sampling stratum (T) | Brand subreddits/owner forums; car subreddits; Google business reviews = dealer reviews; r/Tacoma is the city, not the truck |
| P5 | **Core vs peripheral** for this industry ([QA](qa.md)) and boundary calls | Drives Core Recall and rescue priorities | Dealer experience = core; dealer promos with no vehicle = peripheral |
| P6 | **Soft-filter set**: what's collected but often filtered | Keeps hard exclusions for "not about the brand" only | Motorsport, sponsorship/venues, listings, job ads, giveaways, crime, gaming/merch, stock chatter, press wires, heritage, hashtag walls |
| P7 | **Ambiguity sources**: brand and product names that are people, places, common words, adjectives, acronyms, units, file extensions, URL fragments, franchise names, other companies' brands or words in other languages; product codes that collide with other products | Predicts where noise and exclusions will come from | Surnames (Ford), adjectives (MINI), namesake companies (HD Hyundai), franchises (Optimus = Transformers), units ("m3" = cubic metres), file types (.glb), tech products (Apple M4, Intel i5, AMD RX) |
| P8 | **Product naming patterns**: years, generations, versions, sizes, trims, shades, editions; letter/number codes; place-name and word-name products; how people write them | Shapes the "product + qualifier" rules | Model years, trims, two-letter codes (RX, GX), place names (Tacoma, Santa Fe) |
| P9 | **Owned scope**: which accounts count as owned, incl. the boundary for the brand's own works teams, foundations and affiliates vs properties it only sponsors | [06] register | Corporate, product-line, official national accounts and distributors; works motorsport arms owned (pending user call); sponsored F1 team not owned; not dealers, venues, fan/media |
| P10 | **Retail channel**: who sells/services the product and how people name them | Retailer rules and the owned boundary | "<Brand> of <town>", "<Town> <Brand>" |
| P11 | **Sector-specific traps** found so far (update as brands are built) | Saves the next brand from repeating them | See [Automotive](automotive.md) |
| P12 | **Product-category scope** ([categories](languages-and-categories.md)): which products get a child (e.g. current on-sale only), whether sub-brands or performance lines are children, how families are grouped | Makes product categories consistent across brands | `{Brand} Models`, one child per current on-sale nameplate; performance lines fold into the model |

Where a profile decision is a judgement call (P2 cutoff, P5 boundaries, P6 soft set, P9 owned scope, P12), record the proposed default in the decisions log and say the user can overrule it.

## Numbered Boolean layout

Keep these headings in order in the source. In the saved Boolean, use comments for headers and omit operators for empty sections. The lines below describe the contents and are a layout guide, not an executable Boolean. The headings are the same in every industry; "MODELS" means the industry's products.

```
<<<== {Brand} | src v{x.y} | std v0.6 | built {date} | lang sections {en,…} ==>>>
(
<<<[01] BRAND TERMS>>>               brand variants, compounds, misspellings, diacritics, corporate/retail/event compounds. Bare brand word only if it passed R1
<<<[02] STANDALONE MODELS>>>         product names unique enough to run alone (counted bare first)
<<<[03] BRAND-QUALIFIED MODELS>>>    common-word products NEAR brand terms or brand-specific variants/tech; version/year + product
<<<[04] CONTEXT-QUALIFIED MODELS>>>  parent (normally empty)
<<<[04.EN] English>>>                brand/codes NEAR sector context blocks; brand-free products NEAR narrow sector words
<<<[05] HASHTAGS>>>                  explicit whitelist; #Brand* allowed; no bare short-code tags
<<<[06] OWNED ACCOUNTS>>>            @-mentions of the main handles, any network (unscoped)
<<<[06.IG] OWNED — INSTAGRAM>>>      site:instagram.com AND (author:(…))
<<<[06.FB] OWNED — FACEBOOK>>>       site:facebook.com AND (author:("…") OR engagingWith:("…") OR channelId:(…))
<<<[06.X] OWNED — X>>>               site:twitter.com AND (author:(…) OR engagingWith:(…))
<<<[06.TT] OWNED — TIKTOK>>>         site:tiktok.com AND (author:(…))
<<<[07] OWNED SITES & LINKS>>>       owned domains (incl. country domains), video-ID lists; check every value's tokens (§4.6)
<<<[08] COMMUNITIES>>>               brand communities; brand word on sector-specific subreddits/sites (source context)
<<<[09] TITLE MATCHES>>>             title:(Brand NEAR/5 (…)); explicit compounds, no open wildcards
<<<[10] LANGUAGE TERMS>>>            parent (normally empty)
<<<[10.EN] English>>>                local spellings, slang, ownership/use patterns ("my <Brand>", "a <Brand>", "<Brand> users")
)
NOT (
<<<[11] HARD EXCLUSIONS | ENTITIES>>>  people/orgs/places/products sharing the name, with a brand-qualified rescue clause
<<<[12] HARD EXCLUSIONS | LANGUAGE>>>  parent
<<<[12.EN] English>>>                  language-specific false positives (other meanings of the brand word in running text)
<<<[13] HARD EXCLUSIONS | SPAM & JUNK>>>
)
<<<[14] POLICY | NO RETWEETS>>>  NOT engagementType:RETWEET   ← always last unless the user includes retweets
```

- `[NN.LL]` language subsections are wrapped as `(language:ll AND (…))`, so context words and exclusions only act on that language. `language:` must always be paired with terms (`* NOT language:en` is invalid). Each added language gets `[04.LL]`, `[10.LL]` and `[12.LL]` ([languages](languages-and-categories.md)).
- `[06.XX]` network subsections are wrapped with `site:` (codes IG, FB, X, TT, YT). The @-mention line in [06] stays unscoped: *(auto)* hundreds of live posts per brand outside IG/FB/X/TikTok were collected only through `@handle` mentions.
- Source files: `#` metadata lines (brand, version, languages, industry-profile and register versions, changelog, optional `allow_retweets: true` only on the user's instruction), then headers and terms. Blocks go in via `{{BLOCK:name}}` and in-section notes as `<<<note: …>>>`. When rendering manually, join only nonempty include sections with OR inside the include group. Join nonempty exclusions with OR inside their own NOT group. Drop the exclusion group when it is empty. Emit each comment on its own line.
- **Straight quotes and ASCII hyphens only**, in terms and notes. Brandwatch stores `’` as `'` and `–` as `-`, so either breaks the byte-identical readback.
- Version every change (src vX.Y) and keep the previous src/built files as backups. **Build each change from a fixed base version (a backup)**: a generator re-run on an already-edited file duplicates sections (*(auto)* every Spanish section appeared twice in one push).
- Context blocks are versioned files per industry and language (P3):
  - broad sector context (for codes);
  - **narrow** sector words (for qualifying an ambiguous brand word);
  - corporate context: no bare finance words, no bare CEO, no short codes. Put those in tight ordered clauses like `Brand NEAR/1f (stock OR shares)`, or phrases ("<Brand> CEO") where NEAR/1f would also match a namesake ("Mercedes 'The CEO' Moné"). Include gendered role forms in gendered languages (Presidenta, Consejera Delegada);
  - sponsorship/events context (kept so soft filters can use it).
- ⚠️ **A block must not contain the brand it qualifies.** `Brand NEAR/8 (… Brand …)` matches a single occurrence of the brand, i.e. runs the brand bare (*(auto)* a shared corporate block listing rival brands added ~40k noise posts to Kia). Inline a copy without the brand, or keep brand-free variants of shared blocks. The same applies to two-brand rules: their two lists must be disjoint.

## Writing rules

### 4.1 Hard vs soft: the test
> "Would any client ever want to see this mention?" **No** → hard exclusion in the query. **Maybe** → soft filter (BCR Category, see [soft filters](languages-and-categories.md#soft-filters)). If in doubt, it's soft.
- Hard: other people/places/organisations/products with the name (incl. namesake companies and licensed uses of the name for unrelated products, when they aren't the brand's business); unrelated films/titles; non-sector spam and adult content.
- Soft (collected, filterable; adapt via P6): sponsorship, venues, teams and events; classifieds, listings and resale; job ads; competitions and giveaways; crime and theft; games, toys and merch; investor and stock chatter; press wires; heritage and founders; off-topic chatter in brand communities; passing mentions; **hashtag walls and seller tag stuffing (§4.8)**; group affiliates outside the tracked business (pending a user call).
- **Rescue clause** on each [11] entity exclusion where it could remove brand posts. Qualify rescue terms with the brand, e.g. `("Harrison Ford" NOT ("Ford Motor" OR ((Ford OR Fords) NEAR/3 (Mustang OR Bronco))))`.
- ⚠️ **A rescue clause must not list bare product names.** A bare product in the rescue cancels the exclusion it guards (*(auto)* a bare model name in Kia's rescue let "Telluride Film Festival" posts back in). Qualify every product in a rescue with the brand or sector words.
- **Broad context words in a rescue also keep namesake posts that share them** (*(auto)* "electric" kept ~6.2k Nikola Tesla posts). Keep rescues as narrow as the precision check allows, and note the residue as an R&R candidate.
- Rescue clauses must also cover the brand's own sponsored entities (teams, venues, events named after it), or the exclusions remove them.
- Guard exclusion words against their sector meaning: *(auto)* a railway exclusion using "tren" also removed suspension talk ("tren delantero"); use line/station words instead.

### 4.2 Brands and products
- **Ambiguous brand word:**
  - compounds in [01];
  - in [03]: `(Brand OR Brands) NEAR/1f` common-word products and `NEAR/10` distinctive products;
  - in [04.LL]: `NEAR/15` narrow sector block, `NEAR/8` corporate/sponsorship, tight finance/CEO clauses, rival-brand comparisons;
  - sector sources in [08]; ownership/use patterns in [10.LL]; [11] backstop.
- **A brand word that is also a team or club name** (the brand's own sports team, or a team named after it): fans write team and player words, not sector words. `Brand NEAR/8 (team/player/competition words)` rescues most of it (*(auto)* Mercedes F1 16/20, Spanish 19/19) when the bare word fails R1.
- **A brand that runs bare moves the R&R problem from Recall to Relevance.** Recall passes easily because almost every post names the brand; Relevance is dragged down by posts using the brand as a tag, an acronym or a namesake (*(auto)* BMW: Recall 98%, Relevance 85% before fixes). Expect this for short acronym brands.
- **Product names by type:**
  - **Unique** → [02].
  - **Common word / place / person** → [03] with the brand (`NEAR/1f`–`NEAR/10`; tighter for very common words).
  - **Alphanumeric code** → [04] near sector context, or [03] if context is weak.
  - **Number-only name** → brand `NEAR/0f`–`NEAR/2f`.
- **Short letter codes** (two or three capitals) collide with acronyms, file extensions, URL fragments, units, tech products and other brands' trims. *(auto)* GLE/GLA/GLB: forms.gle, Greater London Authority, .glb files. RX/NX/GX: AMD Radeon, Toyota's own GX trim. M2–M8, i3–i7: Apple and Intel chips. They need **a number** (code + number, case-sensitive: `{RX} NEAR/0f 350` or RX350), **a possessive** ("my/our/his/her/their" + `{RX}`), the brand, or a brand-specific source. Case-sensitive codes near generic sector words still fail.
- **Place-name products** (towns, regions) fail year and possessive patterns ("2026 <Town> Film Festival", "our <Town> location"). They pass near narrow sector words or trims **with a place guard**: exclude preposition + place ("in/of/from <Town>") and place-context words (state, city, police, festival). *(auto)* Tacoma 12/12 with the guard, ~50% without. Some place names fail even with sector words (*(auto)* Santa Fe/Santa Cruz in Spanish 0/10).
- **Word-name products** (Venue, Aura, Accent) can fail even near sector words. **Products named like a franchise or IP** (*(auto)* Optimus = Transformers, Autopilot = Copilot/aviation, Plaid = fabric) fail alone in every language. Both need the brand or very narrow product context.
- **Brand-free product rules** only with a strong qualifier: year, generation/version, variant/trim, possessive, or `NEAR/3` narrow sector words. Never for words with big non-sector meanings. Keep common-word products out of brand-free year/version rules. **Check every code in a possessive or brand-free rule against tech products and other brands' products.**
- **Recall is lost in a long tail and won back with many small rules**: casual brand use ("a <Brand>", "<Brand> users", "<Brand> quality", "from <Brand> to <Rival>"), version/year + product, possessive + product, slang, retailer names, service names, one-word compounds, owned channel IDs, title rules for launches, the brand's own programmes and initiatives by name.
- **Brand communities** (brand subreddits, owner or user forums) are a large Recall block: include them in [08]; off-topic comments there are relevant by rule.
- **Hashtags:** explicit whitelist. A hashtag-only wildcard (`#Brand*`) is fine and keeps compound tags. **Don't whitelist bare short-code tags that are also city, team or topic tags** (*(auto)* `#CLE` = Cleveland: ≈ 3.2k weather/sports posts). Use brand-prefixed tags or require a brand word.
- **Braces and phrase matching:**
  - Camel-case product terms need braces (*(auto)* `{MachE}` stops "paper mache"). **Camel-case names that are also words need braces too** (`{ProCeed}` vs "proceed"), as do joined forms that are plural words (`{ModelY}`).
  - **Phrase matching ignores punctuation inside the phrase:** "model's" matches "Model S", and "model <3" matches "model 3". Brace mixed-case phrases (`{"Model S"}`) and count every candidate bare before adopting it.
  - **Hyphenated or alphanumeric codes can match unit notation** (*(auto)* "C-HR" matched "16.0°C HR 65 %" in weather-bot posts) **and URL or video-ID fragments** (*(auto)* "bZ5" in a youtu.be link). Count them in every language. Leave out codes that only matter in markets the project doesn't track.
- **Wildcards:**
  - Don't use open prefix wildcards on short brand tokens (`BRAND*`): they match acronyms and YouTube video IDs in titles (*(auto)* `BMW*` matched BMWT, BMWED, "BmWuW0z7DWI"). List compounds explicitly.
  - Don't use open number wildcards (`20*`): enumerate, or use `20??`.
  - `author:brand*` is fine for discovery, but not when the brand is a first name or has many fan handles (§4.5).
- **Typical Recall wins:** review sites and retailer names. *(auto)* The brand word on Google business reviews (dealer reviews) was 20/20 relevant; "<Brand> of <town>" named dealers.

### 4.3 Other-language and acronym noise
- **Ambiguity can come from other languages tagged as English** (*(auto)* Roman Urdu/Hindi "kia" = did/what), greetings in another language (Māori "Kia ora"), or acronyms (KIA = killed in action). Exclude them in `[12.LL]` with the language's function words (`Brand NEAR/3 (<function words> …)`), each with a sector rescue. Use all-caps `{BRAND}` in acronym rules so mixed-case brand posts aren't hit.
- Check context blocks for words that are function words in that other language (*(auto)* "boot" in the car block matched Urdu "boot").
- **In other markets the brand name may be licensed for unrelated products** (*(auto)* "Hyundai" generators, tools, TVs and air conditioners in Latin America). Exclude them with a market-language noise list plus a sector rescue, and keep the list narrow: screen and tool words also appear in sector posts.

### 4.4 Brand words that are everyday words, and brand lists
- When the brand word is an everyday adjective, noun or verb, **it never runs bare and casing doesn't help in general text**: `{Brand}`/`{BRAND}` are case-sensitive, but title-case and all-caps text carry the same noise (*(auto)* MINI). Qualify every use with products, sector context, ownership patterns ("my/his/… <Brand>") or compounds.
- **Case can help on sector sources:** *(auto)* on car subreddits and sites every capitalised "Mini" in the sample was the car, while lowercase "mini" was about two-thirds the adjective. So require lowercase `{mini}` to sit near sector context there, and let `{Mini}`/`{MINI}` run.
- ⚠️ **Brandwatch ignores commas.** A brand list ("<Rival>, <Brand>, <Rival>") and an everyday use of the word look the same to the query, so list rules can't rely on punctuation. Precision-check every list rule on live data before adding it.
- Nested NEAR clauses need explicit parentheses.

### 4.5 Owned accounts per network (std v0.6)
Account names differ between networks (*(auto)* Kia's Facebook pages post as "Kia America", "Kia UK"; its Instagram accounts as `kiauk`, `kiacanada`; on X as `Kia`, `Kia_Worldwide`). One flat handle list missed owned posts (Kia Facebook: 0 matched) and matched unrelated authors elsewhere (app-store, review-site and forum users with the brand's name). So [06] is split per network and scoped with `site:`.

**Operator behaviour verified in BCR data** (*(auto)* project, 2026-11; re-check if results look odd):

| Network | How owned posts appear | What works |
|---|---|---|
| Instagram | `author` = lowercase handle (dots allowed). Public comments are anonymised | `site:instagram.com AND author:(…)`. `engagingWith` adds nothing. `author:brand*` wildcards work for discovery |
| Facebook | Public pages: `author` = page **display name**; `facebookAuthorId` = page ID; `facebookRole` owner/audience. Pages tracked as owned channels also bring audience comments | `author:("display name")` + `engagingWith:("display name")` (adds comments) + `channelId:(<page IDs>)` (list syntax works). **Use page IDs only when many fan pages share the display name** |
| X | Stored as **`twitter.com`** (`site:x.com` = 0). `author` = handle | `author:(…)` + `engagingWith:(…)` (*(auto)* engagingWith added ~87k replies for one brand handle) |
| TikTok | May not reach the project at all, even when `tiktok` is a content source | Write the section; mark it untestable until data arrives; check with the org's settings |
| YouTube | Channel replies show `author` "@Handle", but `author:` / `engagingWith:` searches return 0 | Not usable for owned identification; `@handle` mentions match, and video-ID lists (`url:` + `site:youtube.com`) in [07] work |
| Other | `pageType:` searches return 0 for every value | Scope with `site:` |

Facebook/Instagram owned data also needs the page/account tracked as a content source in BCR.

- **Scope of "owned"** (confirm per industry, P9): the brand's corporate, product-line and official national/regional accounts, incl. official national distributors and importers. **Not owned:** retail channel accounts (dealers, stockists, franchisees), venues, sponsored teams, fan/media accounts and owners' clubs, separately owned businesses that share the name, and namesake people's accounts (founders and CEOs are people: their posts count when they name the brand). The brand's own works teams, foundations and affiliates are a user call: record the default and let the user reverse it.
- **Discovery method:** page through `site:<network> AND author:<brand>*` on the live query and the QA net (Facebook: collect `author` + `facebookAuthorId` + `facebookRole`). Keep corporate and national accounts; drop retail channel, venues, teams and fan/media. Count every handle per network before adding it, and record each account with its post count in the window in the project's owned-account register.
  - **When the brand is also a first name, or has many fan handles, `author:brand*` on X is swamped by people.** Use exact known handles (from the brand's site and other networks) plus `engagingWith`, and check each against the data.
  - For each added language, rediscover on that language's net: national accounts for those markets often exist only there. Sometimes none exist.
- **Before pushing a new [06]:** simulate old vs new on the live window. List the posts only the old [06] matched (expect namesake users: noise) and count the net posts only the new [06] matches (upper bound on new collection).

### 4.6 Owned sites and links ([07])
- ⚠️ **A `site:`/`links:` value can be collected as a phrase in post text.** *(auto)* `mini.in` made the live query collect "mini in" in body text: ~4,470 junk posts, ~9% of the query. The API `search` filter doesn't reproduce this, so it was invisible in pre-build tests and surfaced only in the net acceptance test (92.2% FAIL → 99.45% PASS after the fix).
- Check every domain's tokens for a common phrase; use `links:` only for unambiguous domains. **Country domains can leak as phrases in another language** (*(auto)* `ford.es` = "Ford es": left out).
- If the bare brand word already runs, a domain whose tokens all contain it adds no new noise (*(auto)* `bmw.es` kept).

### 4.7 What doesn't work (tested in automotive; don't retry without new evidence)
- Document-level rescue (`Brand AND sector words`): ~50% accurate.
- "Brand minus noise words" (`Brand NOT (politics OR sport …)`): ~39%.
- Title context + body brand: ~50%.
- Bare brand + business verbs (~22%), or + rival brands incl. sister brands (~25%), without tighter guards. A NEAR/20 rival-brand list without sister brands passed at 95%.
- Wider "brand + context word" rules on a surname or first-name brand: 21–77% (namesake people). *(auto)* Driving/crash words and finance words near a first-name brand in Spanish: ~67% and ~40%.
- Case-sensitive braces for an everyday-word brand in general text (§4.4).
- Short letter codes near generic sector words, in any language (§4.2). **English code rules don't transfer to another language:** *(auto)* every Spanish code rule for a two-letter-code brand was rejected (0/9–0/15).
- Brand-free codes near **generic** sector words in another language (metric units, other brands' codes). Use **brand-specific** context (variant, chassis, engine or trim codes) instead (*(auto)* 19–20/20).
- Products on general sector sites without the brand, in a language where the product names are common words (*(auto)* 0/8–0/10 in Spanish).
- A hard tag-stuffing exclusion (§4.8).
- Source context for a bare brand word works but is small; it pays off more for brand-free products.

### 4.8 Hashtag walls, tag stuffing and low-text posts
- **Brandwatch keywords match hashtags** (`Brand` matches `#brand`), so no boolean can separate a brand named in text from a brand used as a tag. Braces don't help either (`{CODE}` matches `#code`).
- **Hard tag-stuffing blocks fail the precision check:** sellers who tag every brand often also name the brand in plain text ("we service <Brand>, <Rival>…"), which is a relevant passing mention. *(auto)* The block failed for all five brands tested (8/18–18/19 noise), and the volume was only ≈ 0.1–0.2% of each query. **Handle walls as a soft filter** ([soft filters](languages-and-categories.md#soft-filters)).
- Low-text posts can't be targeted by a rule (there is no word-count operator). Reach tags and bait phrases (#fyp, #explorepage, "like and share") are the practical proxy. For scoring, use the [QA labelling rules](qa.md#labels).
- Instagram keyword-wall hard exclusions also fail (*(auto)* 7 of 20 sampled removals were real brand posts).

## Before using the Boolean

Count each bare candidate and each include section with the brand word absent where possible. A huge count can reflect a wildcard, a self-NEAR, a phrase leak or an unrelated namesake. For the R1 bare-brand test, use a random sample of draft misses from the bare-brand slice with sector context removed. Apply proposed namesake exclusions and adopt the bare word only at roughly 85% relevant or higher. Test this separately for each language. Everyday-word brands still need guards in general text. A pre-build sample of about 60 posts from the full draft can catch obvious bugs before saving.

Group all ORs, wrap each inner NOT clause and nested proximity clause, and keep context terms disjoint from the term they qualify. Use explicit title checks. Treat the observed encoded search limit of about 32 kB as a diagnostic when a large filter fails; strip comments for API filter tests without changing the saved Boolean. Read [QA](qa.md) for title and X quoted-content differences between collection and search filters.
