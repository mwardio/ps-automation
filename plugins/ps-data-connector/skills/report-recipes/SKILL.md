---
name: report-recipes
description: Builds and runs report recipes for decks. Fills the user's own PowerPoint report deck each period from their report recipe file (a .recipe.json file with "report_recipe"), with Brandwatch (BCR) data read through the PS Data Connector, and draws the deck map (which chart, table and text box shows what) when a recipe is built. Use when the user wants to build or set up a report recipe, a recurring or automated report deck or a report pipeline, asks to run the recipe for a client or period, attaches a recipe file or template, or the connector's report-recipes guide sends you here for a deck. Not for a one-off deck or report.
compatibility: Needs the PS Data Connector with the bcr_run_recipe tool (the full connector URL, not the analyst profile), and Python 3 with python-pptx and openpyxl. Runs where the skill can execute Python and hand back a file (Claude, ChatGPT, Copilot Studio's code interpreter).
---

# Report recipes

A report recipe keeps one of the user's recurring reports as a recipe file,
`<name>.recipe.json`, and re-runs it each period. The file holds the brief
(the report's sections and the user's guidance for each), the data recipe
`bcr_run_recipe` runs, and, for a deck report, the **deck map**: which chart,
table, figure and text box in the user's deck shows which part of the payload.

Each period the script rewrites the deck in place: native chart data (and each
chart's own workbook, so Edit Data shows the new figures), table rows, single
figures (KPI tiles), labels (the period on the cover), and the narrative you
write for each section. It never draws, moves or restyles anything: the
deck's fonts, colours, sizes and positions stay as the user made them.

The connector's `report-recipes` guide (`bcr_get_guide` topic `report-recipes`) covers
building the recipe file: the brief, the recipe, reconciling against an
example. This skill adds the deck: the map when the file is built, and the
fill each period.

## When to use it

- **Build:** the user asks to build, make or set up a report recipe, or a
  recurring (weekly, monthly, quarterly), automated or templated report or
  report pipeline from their own deck. Build the
  recipe file with the connector's guide, then draw the deck map here.
- **Run:** the user attaches a recipe file (or a template) with last period's
  deck, or asks to run, refresh or update the recipe or recurring report for a
  client or period ("run the recipe for Acme for October"). If the recipe file
  is not in the conversation or the project's files, ask for it: the connector
  keeps no recipes, so never rebuild one from memory.
- **War Room:** the user asks for a War Room report or deck on a launch,
  campaign, announcement or issue. Fill the War Room template (below) and run
  it: the template ships its own deck, so nothing needs uploading.
- Any other one-off deck or report is not a recipe: answer it as usual, and
  offer to keep it as a report recipe in one line when it will recur.

## Ask, never assume

- Never choose a project, query, period, competitor set or filter yourself.
- Before any run, **state the dates** and wait for the user's yes: the period
  (a calendar month runs from the 1st to its last day) and, when the brief
  compares, the comparison period. The script proposes the comparison from the
  brief; give `--prior-start/--prior-end` when the user wants another.
- A pause is the user's decision. Show what the script printed, in plain
  words, and let them choose. Never accept a suggested match, skip a target,
  or accept a sentence on their behalf.

## Setup

`H` is `scripts/report_recipes.py` in this skill's folder. Keep the run's files in
a work folder in a writable directory (`rr_map`, `rr_run`); if the working
directory is read-only (Copilot Studio mounts skills read-only), use
`/mnt/data` or `/tmp`. In chat on claude.ai the skill's folder is copied into
the sandbox; if no path was given, `find / -name report_recipes.py -path '*skills/report-recipes/scripts/*' 2>/dev/null`.

Before you start, confirm: `bcr_run_recipe` is among your tools, `python3`
runs, and `python3 -c "import pptx, openpyxl"` works (if not,
`pip install python-pptx openpyxl`). If one is missing and cannot be fixed,
stop. Never fill a deck another way.

When `bcr_run_recipe` is missing: no `bcr_*` tools at all means the connector
is not connected (add it as a custom connector with the URL
`https://mcp.mward.io/bcr`, sign in to Brandwatch, and start a new chat). Other
`bcr_*` tools but no `bcr_run_recipe` means a narrower URL such as
`/bcr/analyst`: add it again with the full URL.

`python3 "$H" locate` finds the attached files (recipe files, decks, payload
parts) wherever the host put them. `python3 "$H" inspect --file F [--deck D]`
says what a recipe file is (filled or a template, mapped or not) and whether it
can run.

Every command prints a `STATUS:` line and the exact next command. Follow it.
When a command says to read a task, read all of it (`show ... --part N` for
each part when it says there are several) before acting on it.

## Running a mapped recipe file (each period)

1. `inspect --file <file> --deck <deck>`. A template asks for its answers
   first (below). A file that ships its own deck (the War Room template) needs
   no `--deck` here or in `start`.
2. State the dates and wait for the user's yes.
3. `start --work rr_run --file <file> --deck <last period's deck> --period-start
   YYYY-MM-DD --period-end YYYY-MM-DD`. This checks the deck against the map
   **before any data is pulled**.
   - `STATUS: PAUSED`: the deck does not match the map somewhere (a chart was
     replaced, a slide moved without a title to find it by, a tile was retyped).
     Nothing is written. Show the user the lines and their options: continue on
     what is sure (`resolve --sure-only`), fix the deck and attach it again
     (`resolve --deck`), or update the map (`resolve --map`, or
     `resolve --accept <id>` for a suggested match they agree with).
4. `STATUS: NEEDS DATA`: read the `recipe-call` task and call `bcr_run_recipe`
   with exactly its arguments. Save each part of the result to
   `rr_run/parts/part-<n>.json`, exactly as returned (from Python with a raw
   triple-quoted string; fetch missing parts with mode part). If your
   environment saved the tool result to a file, save or pass that file instead
   (`ingest --file`). Then `ingest --work rr_run`, which verifies every part's
   check, the payload's SHA-256, the recipe and the dates.
5. `STATUS: NEEDS TEXT`: read the `narrative` task. It gives each narrative box
   its section, the user's guidance, its room, last period's text, and this
   period's fields. Write the JSON it asks for, then `check-text`.
   - `STATUS: TEXT NOT PLACED`: each listed sentence holds a figure, date,
     quote or name the payload does not, or a box is over its room. Rewrite from
     the fields. When the user says a figure is theirs (not from Brandwatch),
     `check-text --accept <id>` lets that exact sentence through.
6. `write --work rr_run`. It writes the deck, reads every target back from the
   saved file (charts, their workbooks, tables, text), and saves the run notes.
7. Hand back the deck, and the recipe file again if the map changed. Tell the
   user in a few lines: the dates, what was updated, what was left as it was and
   why (the run notes and the slides' notes list each one), and the pictures
   that are never refreshed. Say they should look at the deck before it goes
   out.

Run modes (`start --mode`): `everything` (the default), `figures` (charts,
tables, tiles and labels; the text stays), `narrative` (the text and labels
only), `check` (the deck check and the data, writing nothing). A user who
edits the text themselves wants `figures`.

## Drawing the deck map (once, when the file is built)

The recipe file comes from the guide's build (or `pack`, below). The user
attaches last period's deck.

1. `map --work rr_map --file <file> --deck <deck>`, then read the `map` task
   whole. It holds the rules, the brief's sections, the payload catalogue (every
   field the recipe's payload will have) and the deck's inventory (each shape,
   each chart's series with its values, each paragraph's runs).
2. Write the map as the task says, then `map-check`. Fix what it reports.
3. Show the user the table `map-check` prints and ask them to confirm it.
   Change what they ask and check again.
4. `map-accept` saves the recipe file with the map in it. Give the user that
   file: it is the one they keep and attach each period.

A deck map is only as good as the inventory read. Check each chart's values,
not just its series names: a name can be broken (`#REF!`) or typed over. Read
what the inventory says about typed data labels, cells on two lines and signed
figures typed in colour, and map them as the task shows. Map figures the
payload does not hold as `needs_data` with a note; never map them to
something close.

## Templates

A template is a recipe file with `{{placeholders}}` (a project, queries, a
subject, topics) and the questions to ask in `brief.parameters`. Ask the user
every question in one message, then either:

- `fill --file <template> --answers answers.json --out <name>.recipe.json`
  for a file the user keeps for that project (next time only the dates are
  asked), or
- `start ... --answers answers.json` to fill it for one run.

A topic answer is `"Label: search"`. An optional slot left empty drops the
pulls and outputs that read it. In a template's own deck map, the targets that
need that slot are emptied (the text goes, the box stays); in a map drawn on
the user's deck they are left as they are, with a note. Map a template's deck
from a filled copy.

`templates/war-room.recipe.json` is a generic War Room template: volume and
reach against a baseline, peak days, sentiment, sources, up to six topics, top
stories, posts, accounts and hashtags, and seven sections of narrative. It asks
for the project, queries, timezone, brand, the moment's name, what the moment
is, its market, the topics and the brand's own account (optional), and an
optional intake: the objectives, the questions the report must answer, the key
messages and the audience. Ask the intake in the same message, marked
optional, and never press for it. Offer to track each key message as a topic
with its own search, or it is written about but not measured. Its baseline is the run's comparison period: ask the user for it
(`start --prior-start/--prior-end`).

It ships its own deck, `templates/war-room.pptx`, with the deck map drawn on
it: `start` uses that deck when no `--deck` is given, so the user attaches
nothing. Give `--deck` only when the user brings their own War Room deck with
the same layout. It is a snapshot of how the moment is landing, not a
campaign scorecard: it has no objectives or key messages to score against.

## Packing a file

`pack --out <name> --name "<report name>" --brief brief.json --recipe
recipe.json --sha <recipe_sha256>` builds a recipe file from its parts
(`--base <file>` takes the parts not given from an existing file; `--map`
adds a deck map). The `--sha` is the hash `bcr_run_recipe` mode validate
returned for that recipe: the script refuses a recipe that changed after it
was validated.

## Writing the narrative

The narrative is the report's value; the script only keeps it honest.

- Answer the section's question from its fields, following the user's
  guidance in their own words and the brief's voice.
- Every figure is a payload value, printed as the fields show it or rounded
  the way a reader rounds. No arithmetic of your own: a difference or ratio
  that is not a field is not written.
- Dates are days the payload holds. Quote only text the payload holds. Name
  only outlets, authors and brands in the fields or the allowed references.
- Stay within each box's room. Nothing is shrunk to fit.
- `**words**` make words bold in the box's own bold style. No other markup.
- A cause is a hypothesis unless a mention says so. When the data cannot
  answer a section, say so in one sentence.
