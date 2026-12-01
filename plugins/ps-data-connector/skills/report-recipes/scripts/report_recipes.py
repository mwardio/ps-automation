#!/usr/bin/env python3
"""Report recipes: fills a user's own report deck from a report recipe file.

A report recipe file (``<name>.recipe.json``, marker ``report_recipe``) holds a
recurring report: the brief (who it is for, its sections and the user's own guidance
for each), the data recipe the PS Data Connector tool ``bcr_run_recipe`` runs against
Brandwatch, the recipe's hash and, for a deck report, the **deck map**: which chart,
table and text box on which slide shows which payload field or brief section. The
user attaches last period's deck on every run; the deck itself is never stored.

Figures, tables and native charts are written by this script, from the payload, and
read back from the saved file. Narrative is written by the model, one file per run;
this script places it paragraph by paragraph in the deck's own formatting after a
number check (every figure in a sentence must be a payload value). Nothing but text
and chart data changes: fonts, sizes, colours and positions stay as the deck has them.

  locate      Find the skill and the uploaded files, and say what each one is.
  inspect     Read a recipe file (and a deck): the brief, the recipe, the deck map.
  inventory   List every slide and every chart, table, text box and picture of a deck.
  pack        Assemble and check a recipe file from its parts (never type one by hand).
  fill        Fill a template recipe file's placeholders from the user's answers.
  map         Write the task for drawing a deck map.
  map-check   Check a deck map against the deck, the recipe and the brief.
  map-accept  Save the confirmed deck map into the recipe file.
  start       Check the deck against the map before any data is pulled; write the
              bcr_run_recipe call. Stops with STATUS: PAUSED on anything unsure.
  resolve     Act on the user's choice after a pause.
  ingest      Verify the payload parts bcr_run_recipe returned.
  check-text  Check the narrative file: figures, names, quotes and fit.
  write       Write the deck, read it back and build the run notes.
  show        Print a task or an output in parts.
  status      Where a run stands and what to do next.

Standard library + python-pptx + openpyxl only. No network access is attempted.
"""

from __future__ import annotations

import argparse
import calendar
import copy
import hashlib
import io
import json
import math
import os
import re
import shutil
import sys
import zipfile
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
VERSION = "1.0.0"

# ---------------------------------------------------------------------------
# Limits and names
# ---------------------------------------------------------------------------

PART_BYTES = 30_000  # UTF-8 bytes per printed part: Copilot Studio shows about 40 KB of output whole
MAX_FILE_MB = 16  # code interpreter per-file limit
FILE_MARKER = "report_recipe"
FILE_VERSION = 1
MAP_VERSION = 1
RECIPE_VERSION = 1
RECIPE_TOOL = "bcr_run_recipe"
PAYLOAD_MARKER = "bcr_recipe_payload"
PLACEHOLDER = re.compile(r"\{\{\s*([A-Za-z][A-Za-z0-9_]*)\s*\}\}")
PARAMETER_KINDS = ("project", "queries", "query", "category", "tag", "text", "timezone", "topic", "intake")
#: An intake answer is background for the writer (the objectives, the questions to answer), not a
#: placeholder: it reaches the narrative task in the user's words and changes no figure.
INTAKE_KIND = "intake"
OUTPUT_FORMS = ("document", "deck")

FIGURE_KINDS = ("chart", "table", "text")
KINDS = (*FIGURE_KINDS, "label", "narrative", "needs_data")
ROW_POLICIES = {
    "chart": ("fit", "fixed", "template_order", "roll"),
    "table": ("blank", "grow", "template_order"),
}
COLOR_POLICIES = ("position", "identity")
AXIS_POLICIES = ("auto", "keep", "free")
ABSENT_POLICIES = ("zero", "blank")
UNSUPPORTED_CHARTS = ("XY_", "BUBBLE", "SURFACE", "STOCK", "RADAR")
POSITION_TOLERANCE = 457_200  # EMU (half an inch): "the same place on the slide"
RUN_MODES = ("everything", "figures", "narrative", "check")

STATE_FOUND = "found"
STATE_MOVED = "moved"  # found on another slide number; sure
STATE_RENAMED = "renamed"  # name gone, one shape fits; needs the user's OK
STATE_CHANGED = "changed"  # found, but it no longer looks like the map says
STATE_AMBIGUOUS = "ambiguous"  # several shapes fit
STATE_MISSING = "missing"
STATE_NEEDS_DATA = "needs_data"  # the payload has nothing for it (a recipe change, or not from Brandwatch)
STATE_SKIPPED = "skipped"  # the user chose to leave it
STATE_OFF = "off"  # not written in this run mode
SURE = (STATE_FOUND, STATE_MOVED)


class OptionError(ValueError):
    """A file or an option the user has to fix; the message is written for them."""


class MapError(ValueError):
    pass


def _pptx():
    try:
        from pptx import Presentation
    except ImportError:
        raise OptionError("python-pptx is not available in this sandbox, so a deck cannot be read") from None
    return Presentation


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------


def canonical_json(value: Any) -> str:
    """Canonical JSON as the connector hashes it: sorted keys, no spaces, non-ASCII kept."""
    return json.dumps(value, sort_keys=True, separators=(",", ":"), ensure_ascii=False)


def sha256_of(value: Any) -> str:
    return hashlib.sha256(canonical_json(value).encode("utf-8")).hexdigest()


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _norm(text: Any) -> str:
    return " ".join(str(text or "").split()).casefold()


def _load_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def _save_json(path: Path, obj: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _split(text: str, size: int) -> list[str]:
    """Cut *text* into pieces of at most *size* UTF-8 bytes, at line ends where possible."""
    pieces: list[str] = []
    current: list[str] = []
    used = 0
    for line in text.splitlines(keepends=True):
        n = len(line.encode("utf-8"))
        if current and used + n > size:
            pieces.append("".join(current))
            current, used = [], 0
        while n > size:  # one line longer than a part
            cut = line.encode("utf-8")[:size].decode("utf-8", errors="ignore")
            pieces.append(cut)
            line = line[len(cut) :]
            n = len(line.encode("utf-8"))
        current.append(line)
        used += n
    if current:
        pieces.append("".join(current))
    return pieces or [""]


def _print_part(text: str, part: int) -> None:
    pieces = _split(text, PART_BYTES)
    n = max(1, min(part, len(pieces)))
    print(pieces[n - 1], end="")
    if len(pieces) > 1:
        print(f"\n[part {n} of {len(pieces)}]" + (f" next: --part {n + 1}" if n < len(pieces) else " Complete"))


# ---------------------------------------------------------------------------
# Dates and labels (plain calendar dates: the user states them, the script names them)
# ---------------------------------------------------------------------------

MONTH_NAMES = {
    "en": list(calendar.month_name)[1:],
    "fr": "janvier février mars avril mai juin juillet août septembre octobre novembre décembre".split(),
    "de": "Januar Februar März April Mai Juni Juli August September Oktober November Dezember".split(),
    "es": "enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre".split(),
    "it": "gennaio febbraio marzo aprile maggio giugno luglio agosto settembre ottobre novembre dicembre".split(),
}
_ALL_MONTHS = {
    name.casefold(): i + 1 for names in MONTH_NAMES.values() for i, name in enumerate(names) if len(name) > 2
}
_ALL_MONTHS.update({calendar.month_abbr[i].casefold(): i for i in range(1, 13)})
_ALL_MONTHS.update({"sept": 9})


def _month(d: date, lang: str, short: bool = False) -> str:
    name = MONTH_NAMES.get(lang, MONTH_NAMES["en"])[d.month - 1]
    return name[:3] if short else name


def _strftime(d: date, pattern: str, lang: str = "en") -> str:
    """strftime with %-d / %-m (no leading zero) and month names in the report's language."""
    pattern = pattern.replace("%-d", str(d.day)).replace("%-m", str(d.month))
    pattern = pattern.replace("%B", _month(d, lang).replace("%", "%%")).replace("%b", _month(d, lang, True))
    return d.strftime(pattern)


def _whole_months(start: date, end: date) -> int:
    """How many whole calendar months start..end covers (0 if it is not whole months)."""
    if start.day != 1 or (end + timedelta(days=1)).day != 1:
        return 0
    return (end.year - start.year) * 12 + end.month - start.month + 1


def _add_months(d: date, n: int) -> date:
    y, m = divmod(d.month - 1 + n, 12)
    return date(d.year + y, m + 1, 1)


def period_label(start: date, end: date, lang: str = "en") -> str:
    months = _whole_months(start, end)
    if months == 1:
        return f"{_month(start, lang)} {start.year}"
    if months == 3 and start.month in (1, 4, 7, 10):
        return f"Q{(start.month - 1) // 3 + 1} {start.year}"
    if months == 12 and start.month == 1:
        return str(start.year)
    if months:
        return f"{_month(start, lang)} – {_month(end, lang)} {end.year}"
    if start.year == end.year and start.month == end.month:
        return f"{start.day}–{end.day} {_month(end, lang)} {end.year}"
    if start.year == end.year:
        return f"{start.day} {_month(start, lang)} – {end.day} {_month(end, lang)} {end.year}"
    return f"{start.day} {_month(start, lang)} {start.year} – {end.day} {_month(end, lang)} {end.year}"


def _quarter(d: date) -> str:
    """Q1 to Q4: the calendar quarter a day falls in (a quarterly report's start)."""
    return f"Q{(d.month - 1) // 3 + 1}"


def default_prior(start: date, end: date, comparison: str) -> tuple[date, date] | None:
    """The comparison period the brief asks for: the period just before, or a year earlier."""
    c = _norm(comparison).replace("_", " ")
    if not c or c in ("none", "no", "nothing", "no comparison"):
        return None
    if "year" in c:
        try:
            return start.replace(year=start.year - 1), end.replace(year=end.year - 1)
        except ValueError:  # 29 February
            return start.replace(year=start.year - 1, day=28), end.replace(year=end.year - 1, day=28)
    months = _whole_months(start, end)
    if months:
        first = _add_months(start, -months)
        return first, start - timedelta(days=1)
    days = (end - start).days + 1
    return start - timedelta(days=days), start - timedelta(days=1)


def _parse_day(text: str, what: str) -> date:
    try:
        return date.fromisoformat(str(text).strip())
    except ValueError:
        raise OptionError(f"{what} must be a date as YYYY-MM-DD, not {text!r}") from None


# ---------------------------------------------------------------------------
# The recipe file
# ---------------------------------------------------------------------------


def placeholders(value: Any, path: str = "") -> list[tuple[str, str]]:
    """Every ``{{name}}`` in ``value``, as (path, name), in document order."""
    found: list[tuple[str, str]] = []
    if isinstance(value, str):
        found += [(path or "recipe", m.group(1)) for m in PLACEHOLDER.finditer(value)]
    elif isinstance(value, dict):
        for key, item in value.items():
            where = f"{path}.{key}" if path else str(key)
            found += [(where, m.group(1)) for m in PLACEHOLDER.finditer(str(key))]
            found += placeholders(item, where)
    elif isinstance(value, list):
        for i, item in enumerate(value):
            found += placeholders(item, f"{path}[{i}]")
    return found


def _slot(name: str) -> str:
    """The parameter a placeholder belongs to: topic_1 fills {{topic_1_label}} and {{topic_1_search}}."""
    return re.sub(r"_(label|search)$", "", name)


class RecipeFile:
    """A report recipe file, read and checked."""

    def __init__(self, raw: dict[str, Any], path: Path | None = None) -> None:
        self.raw = raw
        self.path = path
        self.brief: dict[str, Any] = raw.get("brief") if isinstance(raw.get("brief"), dict) else {}
        self.recipe: dict[str, Any] = raw.get("recipe") if isinstance(raw.get("recipe"), dict) else {}
        self.deck_map: dict[str, Any] | None = raw.get("deck_map") if isinstance(raw.get("deck_map"), dict) else None
        self.parameters: list[dict[str, Any]] = [
            p for p in (self.brief.get("parameters") or []) if isinstance(p, dict)
        ]
        self.template = bool(placeholders(self.recipe))

    @property
    def name(self) -> str:
        return str(self.raw.get("name") or self.recipe.get("report_type") or "report")

    @property
    def client(self) -> str:
        return str(self.brief.get("client") or self.recipe.get("client") or "").strip()

    @property
    def language(self) -> str:
        lang = str(self.brief.get("language") or "en").strip().lower()[:2]
        return lang if lang in MONTH_NAMES else "en"

    @property
    def stem(self) -> str:
        if self.path is not None:
            return re.sub(r"\.recipe$", "", self.path.stem)
        return re.sub(r"[^\w\-]+", "-", self.name.lower()).strip("-") or "report"

    def sections(self) -> dict[str, dict[str, Any]]:
        return {
            str(s.get("id")): s for s in (self.brief.get("sections") or []) if isinstance(s, dict) and s.get("id")
        }

    def label_values(self) -> dict[str, str]:
        filled = self.brief.get("filled") if isinstance(self.brief.get("filled"), dict) else {}
        return {str(k): str(v) for k, v in (filled.get("values") or {}).items()}

    def intake(self) -> list[dict[str, str]]:
        """The user's intake answers (objectives, questions to answer), in their words."""
        filled = self.brief.get("filled") if isinstance(self.brief.get("filled"), dict) else {}
        return [i for i in (filled.get("intake") or []) if isinstance(i, dict) and i.get("answer")]

    def dropped(self) -> set[str]:
        filled = self.brief.get("filled") if isinstance(self.brief.get("filled"), dict) else {}
        return set(filled.get("dropped_outputs") or [])

    def recipe_sha256(self) -> str:
        return sha256_of(self.recipe)

    def problems(self, *, deck_map: bool = True) -> list[str]:
        """Everything that stops this file being run (a template only needs filling)."""
        out: list[str] = []
        if self.raw.get(FILE_MARKER) != FILE_VERSION:
            out.append(f"{FILE_MARKER} must be {FILE_VERSION}, not {self.raw.get(FILE_MARKER)!r}")
        if not self.recipe:
            out.append("the file has no recipe object (the data recipe goes under 'recipe')")
            return out
        out += check_recipe(self.recipe, template=self.template)
        if not self.brief:
            out.append("the file has no brief")
        lists = (self.deck_map or {}).get("lists")
        out += check_brief(self.brief, None if self.template else payload_catalogue(self.recipe, lists), self.template)
        if self.template:
            out += check_parameters(self.recipe, self.parameters)
            if self.raw.get("recipe_sha256"):
                out.append("a template has no recipe_sha256 (the hash exists once its placeholders are filled)")
        else:
            sha = self.raw.get("recipe_sha256")
            if not isinstance(sha, str) or not re.fullmatch(r"[0-9a-f]{64}", sha.strip().lower()):
                out.append("recipe_sha256 must be the 64-character hash a validate call returned")
            elif sha.strip().lower() != self.recipe_sha256():
                out.append(
                    "the recipe does not match its recipe_sha256: it was changed after it was validated. "
                    f"Validate it again (it now hashes to {self.recipe_sha256()}) and pack the file with the new hash"
                )
        if deck_map and self.deck_map is not None:
            cat = None if self.template else payload_catalogue(self.recipe, lists)
            mp = self.deck_map
            if not self.template and isinstance(mp.get("targets"), list):
                # Targets for a slot the answers left empty are emptied at write time.
                labels, dropped = self.label_values(), self.dropped()
                mp = _without(mp, {t.get("id") for t in mp["targets"] if isinstance(t, dict)
                                   and t.get("needs") and empty_slot(t, labels, dropped)})
                mp = _without_dropped_points(mp, dropped)
            errors, _ = validate_map(mp, cat, sections=set(self.sections()), labels=self.label_keys())
            out += [f"deck_map: {e}" for e in errors]
        return out

    def label_keys(self) -> set[str]:
        names = {str(p.get("name")) for p in self.parameters if p.get("name")}
        topics = {f"{p.get('name')}_label" for p in self.parameters if p.get("kind") == "topic" and p.get("name")}
        return {*LABEL_KEYS, *self.label_values(), *names, *topics}

    def bundled_deck(self) -> Path | None:
        """The deck a template ships with (its ``deck``), so a run needs none attached.

        Looked for beside the recipe file, then in the skill's own templates folder.
        """
        name = self.raw.get("deck")
        if not isinstance(name, str) or not name.strip() or Path(name).name != name:
            return None
        places = [self.path.parent] if self.path is not None else []
        for folder in (*places, HERE.parent / "templates"):
            if (folder / name).is_file():
                return folder / name
        return None


def check_recipe(recipe: Any, *, template: bool = False) -> list[str]:
    """The checks a run needs before it goes to the connector (the connector checks the rest)."""
    if not isinstance(recipe, dict):
        return ["the recipe is not a JSON object"]
    out = []
    if recipe.get("recipe_version") != RECIPE_VERSION:
        out.append(f"recipe.recipe_version must be {RECIPE_VERSION}")
    if not isinstance(recipe.get("report_type"), str) or not re.fullmatch(
        r"[a-z0-9][a-z0-9_]{0,63}", recipe.get("report_type") or ""
    ):
        out.append("recipe.report_type must be a slug such as acme_monthly")
    if not template and not isinstance(recipe.get("project_id"), int):
        out.append("recipe.project_id must be the project's number")
    for key in ("scope", "pulls", "outputs"):
        if not isinstance(recipe.get(key), dict) or not recipe[key]:
            out.append(f"recipe.{key} is missing")
    return out


def check_brief(brief: dict, catalogue: dict | None, template: bool) -> list[str]:
    out = []
    for key in ("client", "cadence"):
        if not isinstance(brief.get(key), str) or not brief[key].strip():
            out.append(f"brief.{key} is missing")
    if brief.get("output") is not None and brief["output"] not in OUTPUT_FORMS:
        out.append(f"brief.output must be one of {', '.join(OUTPUT_FORMS)}")
    sections = brief.get("sections")
    if not isinstance(sections, list) or not sections:
        return [*out, "brief.sections must list the report's sections, in order"]
    seen: set[str] = set()
    for i, s in enumerate(sections, start=1):
        where = f"brief.sections[{i}]"
        if not isinstance(s, dict):
            out.append(f"{where} is not an object")
            continue
        sid = s.get("id")
        if not isinstance(sid, str) or not re.fullmatch(r"[a-z0-9][a-z0-9-]{0,63}", sid):
            out.append(f"{where}.id must be a short slug (lower case, digits, -)")
        elif sid in seen:
            out.append(f"{where}.id {sid!r} is used twice")
        else:
            seen.add(sid)
        for key in ("title", "answers"):
            if not isinstance(s.get(key), str) or not s[key].strip():
                out.append(f"{where}.{key} is missing")
        if not isinstance(s.get("guidance", ""), str):
            out.append(f"{where}.guidance must be the user's words, as text")
        fields = s.get("fields", [])
        if not isinstance(fields, list) or not all(isinstance(f, str) for f in fields):
            out.append(f"{where}.fields must be a list of payload paths")
            continue
        if catalogue is not None:
            for f in fields:
                if f not in catalogue:
                    out.append(f"{where}.fields: {f!r} is not an output of the recipe")
    return out


def check_parameters(recipe: dict, parameters: list[dict]) -> list[str]:
    out = []
    names = set()
    for i, p in enumerate(parameters, start=1):
        where = f"brief.parameters[{i}]"
        name = p.get("name")
        if not isinstance(name, str) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", name):
            out.append(f"{where}.name must be the placeholder's name")
            continue
        names.add(name)
        if not isinstance(p.get("ask"), str) or not p["ask"].strip():
            out.append(f"{where} ({name}) needs ask: the question to put to the user")
        if p.get("kind") not in PARAMETER_KINDS:
            out.append(f"{where} ({name}): kind must be one of {', '.join(PARAMETER_KINDS)}")
    for where, name in placeholders(recipe):
        if name not in names and _slot(name) not in names:
            out.append(f"recipe.{where}: the placeholder {{{{{name}}}}} has no parameter in brief.parameters")
    return out


def load_file(path: str | Path) -> RecipeFile:
    p = Path(path)
    if not p.is_file():
        raise OptionError(f"recipe file not found: {p}")
    try:
        raw = _load_json(p)
    except json.JSONDecodeError as exc:
        raise OptionError(f"{p.name} is not valid JSON: {exc}") from None
    if not isinstance(raw, dict) or FILE_MARKER not in raw:
        if isinstance(raw, dict) and "pulls" in raw and "recipe_version" in raw:
            raise OptionError(
                f"{p.name} is a bare data recipe, not a report recipe file. Build the file around it with pack."
            )
        raise OptionError(f"{p.name} is not a report recipe file (it has no {FILE_MARKER!r} key)")
    return RecipeFile(raw, p)


# ---------------------------------------------------------------------------
# Templates: filling the placeholders from the user's answers
# ---------------------------------------------------------------------------


def _answer_value(param: dict, raw: Any) -> Any:
    """An answer as the value its placeholder stands for (a number for a project, a list for queries)."""
    kind = param.get("kind")
    name = param["name"]
    if kind in ("project", "query", "category"):
        try:
            return int(str(raw).strip())
        except ValueError:
            raise OptionError(f"{name}: {raw!r} is not an id (a number)") from None
    if kind == "queries":
        items = raw if isinstance(raw, list) else re.findall(r"\d+", str(raw))
        try:
            ids = [int(str(x).strip()) for x in items]
        except ValueError:
            raise OptionError(f"{name}: {raw!r} is not a list of query ids") from None
        if not ids:
            raise OptionError(f"{name}: give at least one query id")
        return ids
    if kind == "topic":
        if isinstance(raw, dict):
            label, search = raw.get("label"), raw.get("search")
        else:
            label, _, search = str(raw).partition(":")
        if not str(label or "").strip() or not str(search or "").strip():
            raise OptionError(f"{name}: a topic needs a label and its search, e.g. 'Running: running OR marathon'")
        return {"label": str(label).strip(), "search": str(search).strip()}
    if kind == INTAKE_KIND and isinstance(raw, list):
        return "; ".join(str(x).strip() for x in raw if str(x).strip())
    return str(raw).strip()


def _substitute(value: Any, values: dict[str, Any]) -> Any:
    if isinstance(value, str):
        whole = PLACEHOLDER.fullmatch(value.strip())
        if whole and whole.group(1) in values:
            return copy.deepcopy(values[whole.group(1)])
        return PLACEHOLDER.sub(
            lambda m: (
                str(values[m.group(1)]) if not isinstance(values.get(m.group(1)), (list, dict)) else m.group(0)
            )
            if m.group(1) in values
            else m.group(0),
            value,
        )
    if isinstance(value, dict):
        return {_substitute(k, values): _substitute(v, values) for k, v in value.items()}
    if isinstance(value, list):
        return [_substitute(v, values) for v in value]
    return value


def _reads(spec: Any, pulls: set[str]) -> bool:
    """True when an output spec reads one of ``pulls`` (``from``, or a ``pull.metric`` source)."""
    text = canonical_json(spec)
    return any(re.search(r'"' + re.escape(p) + r'(\.[A-Za-z_]+)?"', text) for p in pulls)


def _compact_topics(params: dict[str, dict], answers: dict[str, Any]) -> dict[str, Any]:
    """The answers with the topics given moved up into the first topic slots, in order.

    Topics 1, 2 and 4 answered fill slots 1 to 3: a deck's topic rows then read from the top
    with no gap, and the empty slots (dropped) are the last ones.
    """
    slots = [n for n, p in params.items() if p.get("kind") == "topic"]
    given = [answers[n] for n in slots if answers.get(n) not in (None, "", [])]
    out = {k: v for k, v in answers.items() if k not in slots}
    for n, v in zip(slots, given):
        out[n] = v
    return out


def fill_template(rf: RecipeFile, answers: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    """(filled file, notes). Optional slots left empty drop their pulls and the outputs reading them."""
    if not rf.template:
        raise OptionError("this recipe file is not a template: it has no placeholders to fill")
    params = {p["name"]: p for p in rf.parameters if isinstance(p.get("name"), str)}
    missing = [
        f"{n} ({p.get('ask', '')})"
        for n, p in params.items()
        if not p.get("optional") and (answers.get(n) in (None, "", []))
    ]
    if missing:
        raise OptionError("ask the user for: " + "; ".join(missing))
    unknown = sorted(set(answers) - set(params))
    if unknown:
        raise OptionError(f"no parameter called {', '.join(unknown)}; the template asks for {', '.join(params)}")
    answers = _compact_topics(params, answers)
    values: dict[str, Any] = {}
    labels: dict[str, str] = {}
    intake: list[dict[str, str]] = []
    empty: list[str] = []
    for name, p in params.items():
        raw = answers.get(name)
        if raw in (None, "", []):
            if p.get("kind") != INTAKE_KIND:
                empty.append(name)
            continue
        v = _answer_value(p, raw)
        if p.get("kind") == INTAKE_KIND:
            if v:
                intake.append({"name": name, "ask": str(p.get("ask", "")), "answer": v})
        elif p.get("kind") == "topic":
            values[f"{name}_label"], values[f"{name}_search"] = v["label"], v["search"]
            labels[f"{name}_label"] = v["label"]
        else:
            values[name] = v
            labels[name] = ", ".join(map(str, v)) if isinstance(v, list) else str(v)
    recipe = copy.deepcopy(rf.recipe)
    notes = []
    dropped_pulls: set[str] = set()
    for name in empty:
        for pull, spec in list((recipe.get("pulls") or {}).items()):
            if any(_slot(n) == name for _, n in placeholders(spec)) or any(
                _slot(n) == name for _, n in placeholders(pull)
            ):
                dropped_pulls.add(pull)
    # A pull that reads a dropped pull (for_each_top) goes too.
    changed = True
    while changed:
        changed = False
        for pull, spec in (recipe.get("pulls") or {}).items():
            if pull not in dropped_pulls and _reads(spec, dropped_pulls):
                dropped_pulls.add(pull)
                changed = True
    for pull in dropped_pulls:
        recipe["pulls"].pop(pull, None)
    dropped_outputs: list[str] = []
    for group in ("kpis", "ranked_lists", "series"):
        specs = (recipe.get("outputs") or {}).get(group) or {}
        for out_name, spec in list(specs.items()):
            if _reads(spec, dropped_pulls):
                specs.pop(out_name)
                dropped_outputs.append(f"{group}.{out_name}")
    # A KPI worked out from dropped KPIs (a topic's share of all mentions) goes too.
    kpi_specs = (recipe.get("outputs") or {}).get("kpis") or {}
    changed = True
    while changed:
        changed = False
        gone = {d.split(".", 1)[1] for d in dropped_outputs if d.startswith("kpis.")}
        for out_name, spec in list(kpi_specs.items()):
            refs = [
                o[4:]
                for op in ("ratio", "difference", "total")
                for o in ((spec or {}).get(op) or [])
                if isinstance(o, str) and o.startswith("kpi:")
            ]
            if any(r in gone for r in refs):
                kpi_specs.pop(out_name)
                dropped_outputs.append(f"kpis.{out_name}")
                changed = True
    if empty:
        notes.append(
            f"left empty: {', '.join(empty)}; dropped {len(dropped_pulls)} pull(s) and "
            f"{len(dropped_outputs)} output(s) that read them"
        )
    recipe = _substitute(recipe, values)
    left = placeholders(recipe)
    if left:
        raise OptionError(
            "placeholders still unfilled: " + ", ".join(sorted({f"{{{{{n}}}}}" for _, n in left}))
        )
    out = copy.deepcopy(rf.raw)
    out["recipe"] = recipe
    brief = out.setdefault("brief", {})
    brief.pop("parameters", None)
    brief["filled"] = {"values": labels, "dropped_outputs": sorted(dropped_outputs)}
    if intake:
        brief["filled"]["intake"] = intake
    for s in brief.get("sections") or []:
        if isinstance(s, dict) and isinstance(s.get("fields"), list):
            s["fields"] = [f for f in s["fields"] if not any(f == d or f.startswith(d + ".") for d in dropped_outputs)]
    if isinstance(brief.get("client"), str):
        brief["client"] = _substitute(brief["client"], values)
    out["recipe_sha256"] = sha256_of(recipe)
    if isinstance(out.get("name"), str):
        out["name"] = _substitute(out["name"], {k: v for k, v in values.items() if not isinstance(v, (list, dict))})
    return out, notes


# ---------------------------------------------------------------------------
# What the payload will hold, read from the recipe (before any data is pulled)
# ---------------------------------------------------------------------------

MENTION_FIELDS = (
    "title",
    "url",
    "publication",
    "domain",
    "author",
    "date",
    "page_type",
    "sentiment",
    "snippet",
    "copies",
    "post_id",
    "text_withheld",
)
DIM_VALUES = {"sentiment": ("positive", "neutral", "negative")}
TIME_DIMS = ("days", "weeks", "months", "quarters", "years", "hours")
KPI_OPS = (
    "sum",
    "share",
    "change_pct",
    "change_abs",
    "prior",
    "share_change_pts",
    "mean",
    "max",
    "min",
    "count",
    "count_distinct",
    "peak",
    "ratio",
    "difference",
    "total",
)


def payload_catalogue(recipe: dict[str, Any], lists: Any = None) -> dict[str, dict[str, Any]]:
    """Every field the recipe's payload will have: path -> {"kind", "fields" (row fields of a list)}.

    ``lists`` is a deck map's ``lists``: rows the script builds from the payload (``lists.<name>``).
    """
    pulls = recipe.get("pulls") or {}
    outputs = recipe.get("outputs") or {}
    cat: dict[str, dict[str, Any]] = {}
    for name, spec in (outputs.get("kpis") or {}).items():
        op = next((k for k in KPI_OPS if k in (spec or {})), "")
        if op == "peak":
            cat[f"kpis.{name}"] = {"kind": "object", "fields": ["label", "value"]}
            cat[f"kpis.{name}.label"] = {"kind": "value"}
            cat[f"kpis.{name}.value"] = {"kind": "number"}
        else:
            cat[f"kpis.{name}"] = {"kind": "number"}
    for name, spec in (outputs.get("ranked_lists") or {}).items():
        spec = spec or {}
        pull = pulls.get(spec.get("from")) or {}
        fields = ["rank", "name", "value"]
        if spec.get("entity") and spec["entity"] != "name":
            fields.append(spec["entity"])
        fields += list(spec.get("extra") or [])
        if spec.get("extra_pct"):
            fields += [f"{x}_pct" for x in spec.get("extra") or []]
        if spec.get("share"):
            fields.append("share_pct")
        if spec.get("compare"):
            fields += ["previous", "change_pct"]
        by = list(pull.get("by") or [])
        if spec.get("breakdown") and len(by) > 1:
            other = [d for d in by if d != (spec.get("group_by") or by[0])]
            if other:
                dim = other[0]
                values = DIM_VALUES.get(dim)
                fields += [f"by_{dim}.{v}" for v in values] if values else [f"by_{dim}.*"]
        if pull.get("kind") == "mentions":
            fields += [f for f in MENTION_FIELDS if f not in fields]
        if pull.get("for_each_top") or any(
            ((p or {}).get("for_each_top") or {}).get("pull") == spec.get("from") for p in pulls.values()
        ):
            fields.append("top_mentions")
        cat[f"ranked_lists.{name}"] = {"kind": "list", "fields": fields}
    for name, spec in (outputs.get("series") or {}).items():
        spec = spec or {}
        pull = pulls.get(spec.get("from")) or {}
        by = list(pull.get("by") or [])
        free = [d for d in by if d not in (spec.get("where") or {})]
        first = (free[:1] or by[:1])[:1]
        key = "date" if first and first[0] in TIME_DIMS else "name"
        fields = [key, *list(spec.get("values") or [])]
        if spec.get("share"):
            fields.append("share_pct")
        cat[f"series.{name}"] = {"kind": "list", "fields": fields}
    for key in ("period.start", "period.end", "period.prior_start", "period.prior_end"):
        cat[key] = {"kind": "value"}
    for name, spec in (lists if isinstance(lists, dict) else {}).items():
        rows = (spec or {}).get("rows") if isinstance(spec, dict) else None
        fields = ["rank"]
        for row in rows if isinstance(rows, list) else []:
            fields += [k for k in (row if isinstance(row, dict) else {}) if k not in fields]
        cat[f"lists.{name}"] = {"kind": "list", "fields": fields}
    return cat


def field_known(fields: list[str], name: str) -> bool:
    if name in fields:
        return True
    head = name.split(".", 1)[0]
    return f"{head}.*" in fields or (head == "top_mentions" and "top_mentions" in fields)


# ---------------------------------------------------------------------------
# Deck inventory
# ---------------------------------------------------------------------------

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _c(tag: str) -> str:
    return f"{{{C_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _iter_shapes(shapes, group: str = ""):
    """(group path, shape) for every shape, inside groups too."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes, f"{group}{shape.name}/")
            continue
        yield group, shape


def slide_title(slide) -> str:
    try:
        title = slide.shapes.title
    except Exception:  # noqa: BLE001 - a broken layout has no title placeholder
        title = None
    if title is not None and title.has_text_frame and title.text_frame.text.strip():
        return " ".join(title.text_frame.text.split())
    for _, shape in _iter_shapes(slide.shapes):
        if shape.has_text_frame and shape.name.lower().startswith("title") and shape.text_frame.text.strip():
            return " ".join(shape.text_frame.text.split())
    return ""


def _plot_types(chart) -> list[str]:
    from pptx.chart.plot import PlotTypeInspector

    out = []
    for plot in chart.plots:
        try:
            out.append(PlotTypeInspector.chart_type(plot).name)
        except Exception:  # noqa: BLE001 - an unusual plot still has an XML tag
            out.append(plot._element.tag.split("}")[-1])
    return out


def _ser_name(ser) -> str:
    tx = ser.find(_c("tx"))
    if tx is None:
        return ""
    v = tx.find(f".//{_c('v')}")
    if v is not None and v.text is not None:
        return v.text
    return "".join(t.text or "" for t in tx.iter(_a("t")))


def _cache_points(ref_parent) -> tuple[list[Any], str | None, bool]:
    """(values by index, formatCode, numeric) of a c:cat or c:val element's cache."""
    if ref_parent is None:
        return [], None, False
    for tag, numeric in (
        ("numRef", True),
        ("strRef", False),
        ("numLit", True),
        ("strLit", False),
        ("multiLvlStrRef", False),
    ):
        ref = ref_parent.find(_c(tag))
        if ref is None:
            continue
        cache = ref if tag.endswith("Lit") else ref.find(_c("numCache" if numeric else "strCache"))
        if tag == "multiLvlStrRef":
            cache = ref.find(_c("multiLvlStrCache"))
            cache = cache.find(_c("lvl")) if cache is not None else None
        if cache is None:
            return [], None, numeric
        count_el = cache.find(_c("ptCount")) if tag != "multiLvlStrRef" else None
        count = int(count_el.get("val")) if count_el is not None else 0
        pts = cache.findall(_c("pt"))
        count = max([count, *[int(p.get("idx")) + 1 for p in pts]]) if pts else count
        values: list[Any] = [None] * count
        for p in pts:
            v = p.find(_c("v"))
            raw = v.text if v is not None else None
            if numeric and raw is not None:
                try:
                    raw = float(raw)
                except ValueError:
                    pass
            values[int(p.get("idx"))] = raw
        fmt = cache.find(_c("formatCode"))
        return values, (fmt.text if fmt is not None else None), numeric
    return [], None, False


def _is_date_format(fmt: str | None) -> bool:
    if not fmt:
        return False
    stripped = re.sub(r'"[^"]*"|\[[^\]]*\]', "", fmt).lower()
    return bool(re.search(r"[dmy]", stripped)) and "0" not in stripped.replace("00", "")


def _excel_date(serial: float) -> date:
    return date(1899, 12, 30) + timedelta(days=int(serial))


def _typed_labels(space) -> list[str]:
    """The text of data labels typed in by hand. A label built from fields (a:fld) refreshes itself."""
    out = []
    for rich in space.findall(f".//{_c('dLbl')}/{_c('tx')}/{_c('rich')}"):
        text = "".join(t.text or "" for t in rich.iter(_a("t"))).strip()
        if rich.find(f".//{_a('fld')}") is None and text:
            out.append(text)
    return out


def chart_facts(chart, *, values: int = 0) -> dict[str, Any]:
    space = chart._chartSpace
    sers = list(space.plotArea.sers)
    cats, cat_fmt, cat_numeric = _cache_points(sers[0].find(_c("cat"))) if sers else ([], None, False)
    date_axis = bool(cat_numeric and (_is_date_format(cat_fmt) or space.find(f".//{_c('dateAx')}") is not None))
    labels = [(_excel_date(v).isoformat() if date_axis and isinstance(v, float) else v) for v in cats]
    ext = space.find(_c("externalData"))
    external = False
    if ext is not None:
        rid = ext.get(f"{{{R_NS}}}id")
        rel = chart.part.rels.get(rid) if rid else None
        external = bool(rel is not None and rel.is_external)
    facts: dict[str, Any] = {
        "chart_type": "+".join(_plot_types(chart)),
        "series": [_ser_name(s) for s in sers],
        "categories": len(cats),
        "category_labels": [str(v) if v is not None else "" for v in labels],
        "date_axis": date_axis,
        "linked_workbook": external,
        "typed_labels": len(typed := _typed_labels(space)),
        "typed_label_texts": typed[:4],
    }
    if values:
        facts["values"] = {
            _ser_name(s): [_tidy(v) for v in _cache_points(s.find(_c("val")))[0][:values]] for s in sers
        }
    return facts


def _tidy(v: Any) -> Any:
    if isinstance(v, float) and math.isfinite(v):
        return int(v) if v == int(v) else round(v, 4)
    return v


def _font_pt(shape) -> float | None:
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size is not None:
                return r.font.size.pt
    return None


def _cell_lines(cell) -> str:
    """A cell's text, its paragraphs on separate lines (a figure over its change)."""
    lines = [" ".join(p.text.split()) for p in cell.text_frame.paragraphs]
    while len(lines) > 1 and not lines[-1]:
        lines.pop()
    return "\n".join(lines)


def _run_color(run) -> str | None:
    rpr = run._r.find(_a("rPr"))
    clr = rpr.find(f"{_a('solidFill')}/{_a('srgbClr')}") if rpr is not None else None
    return clr.get("val").upper() if clr is not None else None


def _sign_colors(paragraphs) -> dict[str, list[str]]:
    """The colours of signed figures typed in the shape (+14% in green, -28% in red), by sign."""
    out: dict[str, list[str]] = {}
    for p in paragraphs:
        runs = list(p.runs)
        for i, r in enumerate(runs):
            t = r.text.strip()
            nxt = runs[i + 1].text.lstrip() if i + 1 < len(runs) else ""
            m = re.match(r"([+\-−–])\s*([\d.,]+)?", t)
            if not m or not (m.group(2) or (t == m.group(1) and nxt[:1].isdigit())):
                continue
            colour = _run_color(r)
            digits = (m.group(2) or re.match(r"[\d.,]*", nxt).group(0)).replace(",", "").strip(".")
            if digits and not digits.strip("0."):
                sign = "zero"
            else:
                sign = "up" if m.group(1) == "+" else "down"
            if colour and colour not in out.setdefault(sign, []):
                out[sign].append(colour)
    return {k: v for k, v in out.items() if v}


def describe(shape, group: str) -> dict[str, Any]:
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    d: dict[str, Any] = {
        "name": shape.name,
        "id": shape.shape_id,
        "group": group.rstrip("/") or None,
        "left": int(shape.left or 0),
        "top": int(shape.top or 0),
        "width": int(shape.width or 0),
        "height": int(shape.height or 0),
    }
    if getattr(shape, "has_chart", False) and shape.has_chart:
        d["kind"] = "chart"
        d.update(chart_facts(shape.chart, values=60))
    elif getattr(shape, "has_table", False) and shape.has_table:
        table = shape.table
        d["kind"] = "table"
        d["rows"] = len(table.rows)
        d["cols"] = len(table.columns)
        d["cells"] = [[_cell_lines(c) for c in row.cells] for row in table.rows]
        d["sign_colors"] = _sign_colors(p for row in table.rows for c in row.cells for p in c.text_frame.paragraphs)
    elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE or (
        shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER and hasattr(shape, "image")
    ):
        d["kind"] = "picture"
    elif shape.has_text_frame:
        d["kind"] = "text"
        d["paragraphs"] = [" ".join(p.text.split()) for p in shape.text_frame.paragraphs]
        d["runs"] = [len(p.runs) for p in shape.text_frame.paragraphs]
        d["links"] = [
            i for i, p in enumerate(shape.text_frame.paragraphs, start=1)
            if any(r.hyperlink.address for r in p.runs)
        ]
        d["sign_colors"] = _sign_colors(shape.text_frame.paragraphs)
        d["font_pt"] = _font_pt(shape)
    else:
        d["kind"] = "other"
    return d


def inventory(prs) -> list[dict[str, Any]]:
    slides = []
    for number, slide in enumerate(prs.slides, start=1):
        shapes = [describe(shape, group) for group, shape in _iter_shapes(slide.shapes)]
        slides.append({"number": number, "title": slide_title(slide), "shapes": shapes})
    return slides


def open_deck(path: Path):
    Presentation = _pptx()
    if not path.is_file():
        raise OptionError(f"deck not found: {path}")
    size_mb = path.stat().st_size / 1_048_576
    try:
        prs = Presentation(str(path))
    except Exception as exc:  # noqa: BLE001 - a damaged or non-pptx file
        raise OptionError(f"{path.name} could not be opened as a PowerPoint deck: {exc}") from None
    return prs, size_mb


def _broken_name(name: str) -> bool:
    return name.strip().startswith("#") or not name.strip()


def inventory_text(slides: list[dict[str, Any]], *, cells: int = 3) -> str:
    """The inventory as plain lines, for the user or the map task."""
    out: list[str] = []
    for s in slides:
        out.append(f"Slide {s['number']}: {s['title'] or '(no title)'}")
        names: dict[str, int] = {}
        for d in s["shapes"]:
            names[d["name"]] = names.get(d["name"], 0) + 1
        for d in s["shapes"]:
            where = f"id {d['id']}" + (f", in group {d['group']}" if d.get("group") else "")
            if names[d["name"]] > 1:
                where += f", one of {names[d['name']]} called this: map it with its id"
            if d["kind"] == "chart":
                labels = d["category_labels"][:cells]
                more = f" … ({d['categories']} in all)" if d["categories"] > cells else ""
                values = d.get("values") or {}
                series = "; ".join(
                    f'"{n}"' + (" (A BROKEN NAME: the workbook's header cell is an error)" if _broken_name(n) else "")
                    + f" {values.get(n, [])[:cells]}"
                    for n in d["series"]
                )
                out.append(
                    f'  chart   "{d["name"]}" ({where}): {d["chart_type"]}; categories {labels}{more}; '
                    f"series {series}"
                    + ("; date axis" if d["date_axis"] else "")
                    + ("; LINKED to an outside workbook" if d["linked_workbook"] else "")
                    + (
                        f"; {d['typed_labels']} data label(s) typed by hand, e.g. {d.get('typed_label_texts', [])}"
                        if d["typed_labels"]
                        else ""
                    )
                )
            elif d["kind"] == "table":
                head = d["cells"][0] if d["cells"] else []
                out.append(
                    f'  table   "{d["name"]}" ({where}): {d["rows"]} rows x {d["cols"]} columns; row 1 {head}'
                )
                for i, row in enumerate(d["cells"][1 : 1 + cells], start=2):
                    out.append(f"          row {i} {row}")
                if d.get("sign_colors"):
                    out.append(f"          signed figures are coloured: {_colors_text(d['sign_colors'])}")
            elif d["kind"] == "text":
                paras = d["paragraphs"]
                shown = [p[:80] + ("…" if len(p) > 80 else "") for p in paras[:6]]
                if any(shown):
                    runs = d.get("runs") or []
                    out.append(
                        f'  text    "{d["name"]}" ({where}): '
                        + " | ".join(
                            f"p{i}"
                            + (f" ({runs[i - 1]} runs)" if i - 1 < len(runs) and runs[i - 1] > 1 else "")
                            + (" (link)" if i in (d.get("links") or []) else "")
                            + f": {t}"
                            for i, t in enumerate(shown, start=1)
                            if t
                        )
                        + (f" (+{len(paras) - 6} more paragraphs)" if len(paras) > 6 else "")
                        + (f"; signed figures coloured: {_colors_text(d['sign_colors'])}" if d.get("sign_colors") else "")
                    )
            elif d["kind"] == "picture":
                out.append(
                    f'  picture "{d["name"]}" ({where}): an image; never refreshed '
                    f"(at {d['left'] / 914_400:.1f}in, {d['top'] / 914_400:.1f}in)"
                )
    return "\n".join(out) + "\n"


def _colors_text(colors: dict[str, list[str]]) -> str:
    marks = {"up": "+", "down": "-", "zero": "0"}
    return ", ".join(f"{marks[k]} {'/'.join(v)}" for k, v in colors.items())


def pictures_by_slide(slides: list[dict[str, Any]]) -> dict[int, list[str]]:
    return {
        s["number"]: [d["name"] for d in s["shapes"] if d["kind"] == "picture"]
        for s in slides
        if any(d["kind"] == "picture" for d in s["shapes"])
    }


# ---------------------------------------------------------------------------
# The deck map
# ---------------------------------------------------------------------------

LABEL_KEYS = (
    "period_label",
    "prior_label",
    "client",
    "period_start",
    "period_end",
    "prior_start",
    "prior_end",
    "month",
    "year",
    "quarter",
    "prior_month",
    "prior_quarter",
)
_LABEL_REF = re.compile(r"\{([A-Za-z][A-Za-z0-9_]*)(?::([^{}]*))?\}")


def validate_map(
    mp: Any,
    catalogue: dict[str, dict[str, Any]] | None = None,
    *,
    sections: set[str] | None = None,
    labels: set[str] | None = None,
) -> tuple[list[str], list[str]]:
    """(errors, notes) for a deck map, against the recipe's catalogue and the brief's sections when given."""
    errors: list[str] = []
    notes: list[str] = []
    labels = set(labels or LABEL_KEYS)
    if not isinstance(mp, dict):
        return ["the deck map is not a JSON object"], notes
    if mp.get("map_version") != MAP_VERSION:
        errors.append(f"map_version must be {MAP_VERSION}")
    errors += _validate_lists(mp.get("lists"), catalogue, labels)
    targets = mp.get("targets")
    if not isinstance(targets, list) or not targets:
        return [*errors, "targets must be a non-empty list"], notes
    seen: set[str] = set()
    used: dict[tuple, str] = {}
    figure_shapes: dict[tuple, str] = {}
    narrative_shapes: dict[tuple, str] = {}
    for i, t in enumerate(targets, start=1):
        where = f"targets[{i}]"
        if not isinstance(t, dict):
            errors.append(f"{where} is not an object")
            continue
        tid = t.get("id")
        if not isinstance(tid, str) or not re.fullmatch(r"[a-z0-9][a-z0-9-]{0,63}", tid or ""):
            errors.append(f"{where}.id must be a short slug (lower case, digits, -)")
        elif tid in seen:
            errors.append(f"{where}.id {tid!r} is used twice")
        else:
            seen.add(tid)
            where = f"target {tid!r}"
        kind = t.get("kind")
        if kind not in KINDS:
            errors.append(f"{where}.kind must be one of {KINDS}")
            continue
        slide = t.get("slide")
        if not isinstance(slide, dict) or not isinstance(slide.get("number"), int) or slide["number"] < 1:
            errors.append(f"{where}.slide needs a number (1 is the first slide)")
            continue
        if slide.get("title") is not None and not isinstance(slide.get("title"), str):
            errors.append(f"{where}.slide.title must be text or null")
        shape = t.get("shape")
        if not isinstance(shape, dict) or not isinstance(shape.get("name"), str) or not shape["name"]:
            errors.append(f"{where}.shape needs the shape's name")
            continue
        if not isinstance(t.get("what"), str) or not t["what"].strip():
            errors.append(f"{where}.what must say in a few words what it shows")
        key = (slide["number"], shape["name"], shape.get("id"))
        needs = t.get("needs")
        if needs is not None:
            items = [needs] if isinstance(needs, str) else needs
            if not isinstance(items, list) or not items or not all(isinstance(n, str) and n for n in items):
                errors.append(f"{where}.needs must be a payload path or label name, or a list of them")
            else:
                for n in items:
                    if "." in n:
                        if catalogue is not None and n not in catalogue:
                            errors.append(f"{where}.needs: {n} is not in the payload")
                    elif n not in labels:
                        errors.append(f"{where}.needs: {{{n}}} is not a label this file has")
        if kind == "needs_data":
            if not isinstance(t.get("note"), str) or not t["note"].strip():
                errors.append(f"{where}.note must say what the payload lacks")
            continue
        data = t.get("data")
        if not isinstance(data, dict):
            errors.append(f"{where}.data is required")
            continue
        policy = t.get("policy") or {}
        if not isinstance(policy, dict):
            errors.append(f"{where}.policy must be an object")
            policy = {}
        if kind in ROW_POLICIES and policy.get("rows") is not None and policy["rows"] not in ROW_POLICIES[kind]:
            errors.append(f"{where}.policy.rows must be one of {ROW_POLICIES[kind]}")
        if kind == "chart":
            if policy.get("colors") is not None and policy["colors"] not in COLOR_POLICIES:
                errors.append(f"{where}.policy.colors must be one of {COLOR_POLICIES}")
            if policy.get("axis") is not None and policy["axis"] not in AXIS_POLICIES:
                errors.append(f"{where}.policy.axis must be one of {AXIS_POLICIES}")
            if policy.get("absent") is not None and policy["absent"] not in ABSENT_POLICIES:
                errors.append(f"{where}.policy.absent must be one of {ABSENT_POLICIES}")
            errors += _validate_chart_data(where, data, catalogue, labels)
            figure_shapes[key] = tid
        elif kind == "table":
            errors += _validate_table_data(where, data, catalogue, labels)
            figure_shapes[key] = tid
        elif kind == "text":
            errors += _validate_text_data(where, data, catalogue, labels)
            figure_shapes[key] = tid
        elif kind == "label":
            errors += _validate_label_data(where, data, labels)
        elif kind == "narrative":
            errors += _validate_narrative_data(where, data, sections)
            narrative_shapes[key] = tid
        if kind in ("text", "label"):
            spot = (*key, int(data.get("paragraph", 1)), data.get("run"))
        elif kind == "narrative":
            spot = (*key, "all")
        else:
            spot = (*key, "all")
        if spot in used:
            errors.append(f"{where} writes the same place as target {used[spot]!r}")
        used[spot] = tid
    for key, tid in narrative_shapes.items():
        if key in figure_shapes:
            errors.append(
                f"target {tid!r}: narrative never goes on a shape that holds a figure "
                f"(target {figure_shapes[key]!r} writes there)"
            )
    return errors, notes


def _validate_lists(lists: Any, catalogue: dict | None, labels: set[str]) -> list[str]:
    """A deck map's ``lists``: rows the script builds from single payload values, then sorts.

    {"topics_by_share": {"rows": [{"name": "{topic_1_label}", "value": "kpis.topic_1_share_pct",
    "volume": "kpis.topic_1_volume"}, ...], "sort": "value"}}. Each row's ``name`` is text (labels
    allowed), every other field a payload path; ``value`` is required. The list reads as
    ``lists.<name>``, highest ``sort`` field first.
    """
    if lists is None:
        return []
    if not isinstance(lists, dict) or not lists:
        return ['lists must map each list name to {"rows": [...], "sort": field}']
    errors: list[str] = []
    for name, spec in lists.items():
        where = f"lists.{name}"
        if not re.fullmatch(r"[a-z][a-z0-9_]{0,63}", str(name)):
            errors.append(f"{where}: a list name is lower case letters, digits and _")
        rows = spec.get("rows") if isinstance(spec, dict) else None
        if not isinstance(rows, list):
            errors.append(f"{where}.rows must list the rows, each with a name and a value")
            continue
        for j, row in enumerate(rows, start=1):
            at = f"{where}.rows[{j}]"
            if (
                not isinstance(row, dict)
                or not isinstance(row.get("name"), str)
                or "value" not in row
            ):
                errors.append(
                    f"{at} needs a name (text, may use labels) and a value (a payload path)"
                )
                continue
            bad = [k for k in _label_refs(row["name"]) if k not in labels]
            if bad:
                errors.append(f"{at}.name uses unknown label(s) {bad}")
            for field, path in row.items():
                if field != "name":
                    errors += _check_path(f"{at}.{field}", path, catalogue, want="value")
        sort = spec.get("sort", "value")
        if not isinstance(sort, str) or not all(isinstance(r, dict) and sort in r for r in rows):
            errors.append(f"{where}.sort must name a field every row has")
    return errors


def derive_lists(
    payload: dict, mp: dict, labels: dict, dropped: set[str], lang: str = "en"
) -> dict:
    """The payload with the deck map's ``lists`` built from it (as ``lists.<name>``).

    A row whose value was left out (an empty topic slot) or is not in the payload is not a row;
    a field naming a row the payload's list lacks this period (no negative mentions) is 0.
    """
    specs = mp.get("lists") if isinstance(mp, dict) else None
    if not isinstance(specs, dict) or not specs:
        return payload
    built: dict[str, list[dict]] = {}
    for name, spec in specs.items():
        rows = []
        for row in spec.get("rows") or []:
            text = apply_labels(row["name"], labels, lang).strip()
            if not text or _label_refs(text) or _is_dropped(row["value"], dropped):
                continue
            value = resolve_path(payload, row["value"])
            if isinstance(value, dict) and "value" in value:
                value = value["value"]
            if _num(value) is None:
                continue
            out: dict[str, Any] = {"name": text, "value": value}
            for field, path in row.items():
                if field in ("name", "value"):
                    continue
                v = resolve_path(payload, path) if not _is_dropped(path, dropped) else _MISSING
                if isinstance(v, dict) and "value" in v:
                    v = v["value"]
                out[field] = (0 if _row_path(path, payload) else None) if v is _MISSING else v
            rows.append(out)
        key = spec.get("sort", "value")
        rows.sort(key=lambda r: -(_num(r.get(key)) or 0))
        built[name] = [{"rank": i, **r} for i, r in enumerate(rows, start=1)]
    return {**payload, "lists": built}


def _check_path(where: str, path: Any, catalogue: dict | None, *, want: str | None = None) -> list[str]:
    if not isinstance(path, str) or not path:
        return [f"{where} must be a payload path such as kpis.total_mentions"]
    if catalogue is None:
        return []
    entry = catalogue.get(path)
    row = row_ref(path)
    if entry is None and row and (catalogue.get(row[0]) or {}).get("kind") == "list":
        # one field of one row: ranked_lists.stories_by_reach.0.publication (0 is the first row) or
        # ranked_lists.sov[Genius Sports].value (the row whose name is Genius Sports)
        fields = catalogue[row[0]].get("fields") or []
        if want == "list":
            return [f"{where}: {path!r} is one value of a row, not a list of rows"]
        if not field_known(fields, row[2]):
            return [
                f"{where}: rows of {row[0]} have no field {row[2]!r} (they have {', '.join(fields)})"
            ]
        top = _HIGHEST.fullmatch(str(row[1]).strip()) if isinstance(row[1], str) else None
        if top and not field_known(fields, top.group(1)):
            return [
                f"{where}: rows of {row[0]} have no field {top.group(1)!r} to rank on "
                f"(they have {', '.join(fields)})"
            ]
        return []
    if entry is None:
        close = [p for p in catalogue if p.split(".")[0] == path.split(".")[0]]
        hint = f" The recipe gives: {', '.join(sorted(close)[:12])}" if close else ""
        return [f"{where}: {path!r} is not in this recipe's payload.{hint}"]
    if want == "list" and entry["kind"] != "list":
        return [f"{where}: {path!r} is a single value, not a list of rows"]
    if want == "value" and entry["kind"] == "list":
        return [f"{where}: {path!r} is a list; name one value"]
    return []


def _check_field(where: str, rows: Any, field: Any, catalogue: dict | None) -> list[str]:
    if not isinstance(field, str) or not field:
        return [f"{where} must name a field of the rows"]
    if catalogue is None or rows not in catalogue:
        return []
    fields = catalogue[rows].get("fields") or []
    if not field_known(fields, field):
        return [f"{where}: rows of {rows} have no field {field!r} (they have {', '.join(fields)})"]
    return []


def _validate_format(where: str, spec: Any) -> list[str]:
    if spec is None:
        return []
    try:
        format_value(1234.5, spec)
    except MapError as exc:
        return [f"{where}: {exc}"]
    return []


def _label_refs(template: str) -> list[str]:
    return [m.group(1) for m in _LABEL_REF.finditer(template)]


def _validate_chart_data(where: str, data: dict, catalogue: dict | None, labels: set[str]) -> list[str]:
    errors: list[str] = []
    series = data.get("series")
    scale = data.get("scale")
    if scale is not None and (
        isinstance(scale, bool) or not isinstance(scale, (int, float)) or not scale
    ):
        errors.append(
            f"{where}.data.scale must be a number such as 0.01 (a chart that holds 24% as 0.24)"
        )
    errors += _validate_format(f"{where}.data.labels", data.get("labels"))
    if "points" in data:
        points = data["points"]
        if not isinstance(points, list) or not points:
            return [f"{where}.data.points must be a list of categories"]
        for j, p in enumerate(points, start=1):
            if not isinstance(p, dict) or not isinstance(p.get("category"), str):
                errors.append(f"{where}.data.points[{j}] needs a category (text, may use {{period_label}})")
                continue
            bad = [k for k in _label_refs(p["category"]) if k not in labels]
            if bad:
                errors.append(f"{where}.data.points[{j}].category uses unknown label(s) {bad}")
            vals = p.get("values")
            if not isinstance(vals, dict) or not vals:
                errors.append(f"{where}.data.points[{j}].values must map each series name to a payload path")
                continue
            for name, path in vals.items():
                errors += _check_path(f"{where}.data.points[{j}].values[{name!r}]", path, catalogue, want="value")
            if "fill" in p:
                errors += _validate_point_fill(f"{where}.data.points[{j}].fill", p["fill"], catalogue)
        if data.get("dropped") not in (None, "skip", "blank"):
            errors.append(f'{where}.data.dropped must be "skip" (the default) or "blank" (keep the place, empty)')
        manual = data.get("manual")
        if manual is not None and (
            not isinstance(manual, list) or not all(isinstance(n, str) and n for n in manual)
        ):
            errors.append(f"{where}.data.manual must list the names of series the user types in")
        return errors
    rows = data.get("rows")
    errors += _check_path(f"{where}.data.rows", rows, catalogue, want="list")
    errors += _check_field(f"{where}.data.category", rows, data.get("category"), catalogue)
    if not isinstance(series, list) or not series:
        errors.append(f"{where}.data.series must list each chart series with the field it shows")
        return errors
    for j, s in enumerate(series, start=1):
        if not isinstance(s, dict) or not isinstance(s.get("series"), str):
            errors.append(f"{where}.data.series[{j}] needs the series name as the chart shows it")
            continue
        if s.get("manual") is not None:
            if s["manual"] is not True or "value" in s:
                errors.append(
                    f'{where}.data.series[{j}]: "manual": true marks a series the user types in (no value)'
                )
            continue
        bad = [k for k in _label_refs(s["series"]) if k not in labels]
        if bad:
            errors.append(f"{where}.data.series[{j}].series uses unknown label(s) {bad}")
        if s.get("constant") is not None:
            if "value" in s or "pick" in s or "rows" in s:
                errors.append(
                    f'{where}.data.series[{j}]: "constant" (one figure on every category) takes no value, pick or rows'
                )
            errors += _check_path(f"{where}.data.series[{j}].constant", s["constant"], catalogue, want="value")
            continue
        own = s.get("rows")
        if own is not None:
            errors += _check_path(f"{where}.data.series[{j}].rows", own, catalogue, want="list")
            errors += _check_field(f"{where}.data.series[{j}].rows: category", own, data.get("category"), catalogue)
        errors += _check_field(f"{where}.data.series[{j}].value", own or rows, s.get("value"), catalogue)
        pick = s.get("pick")
        if pick is not None:
            ways = [k for k in ("top", "except_top") if k in (pick if isinstance(pick, dict) else {})]
            n = pick.get(ways[0]) if len(ways) == 1 else None
            if (
                not isinstance(pick, dict)
                or len(ways) != 1
                or isinstance(n, bool)
                or not isinstance(n, int)
                or n < 1
                or set(pick) - {"top", "except_top", "by"}
            ):
                errors.append(
                    f'{where}.data.series[{j}].pick must be {{"top": n}} or {{"except_top": n}}, '
                    'with an optional "by" field to rank on'
                )
            elif pick.get("by") is not None:
                errors += _check_field(f"{where}.data.series[{j}].pick.by", own or rows, pick["by"], catalogue)
    if all(isinstance(s, dict) and s.get("manual") for s in series):
        errors.append(
            f"{where}.data.series: every series is manual; this chart is not filled from the payload"
        )
    if data.get("limit") is not None and (not isinstance(data["limit"], int) or data["limit"] < 1):
        errors.append(f"{where}.data.limit must be a whole number")
    if data.get("reverse") is not None and not isinstance(data["reverse"], bool):
        errors.append(f"{where}.data.reverse must be true (the chart lists its last row first) or left out")
    pad = data.get("pad")
    if pad is not None and (isinstance(pad, bool) or not isinstance(pad, int) or pad < 1):
        errors.append(
            f"{where}.data.pad must be a whole number (the categories the chart always shows)"
        )
    if "fill" in data:
        errors += _validate_rows_fill(f"{where}.data.fill", data["fill"], rows, catalogue)
    errors += _validate_format(f"{where}.data.category_format", data.get("category_format"))
    return errors


def _validate_rows_fill(where: str, fill: Any, rows: Any, catalogue: dict | None) -> list[str]:
    """A rows chart's highlight: {"top": 2, "by": "negative_pct", "then": "F7922E", "else": "0A8FAD"}."""
    n = fill.get("top") if isinstance(fill, dict) else None
    if (
        not isinstance(fill, dict)
        or isinstance(n, bool)
        or not isinstance(n, int)
        or n < 1
        or set(fill) - {"top", "by", "then", "else"}
    ):
        return [f'{where} must be {{"top": n, "by": field, "then": colour, "else": colour}}']
    errors = _check_field(f"{where}.by", rows, fill.get("by"), catalogue) if fill.get("by") else []
    for key in ("then", "else"):
        c = fill.get(key)
        if not (isinstance(c, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", c)):
            errors.append(f'{where}.{key} must be a colour such as "F7922E"')
    return errors


def rows_fill(fill: dict, rows: list[dict], value: str) -> list[str]:
    """Each row's colour under a rows chart's highlight rule: the ``top`` rows ranked on ``by``
    (above 0) take ``then``, the others ``else``. At most half the rows are highlighted, so two
    topics never show as both "the most negative"."""
    by = fill.get("by") or value
    n = min(int(fill["top"]), len(rows) // 2)
    ranked = sorted(
        (i for i, r in enumerate(rows) if (_num(row_value(r, by)) or 0) > 0),
        key=lambda i: -(_num(row_value(rows[i], by)) or 0),
    )
    top = set(ranked[:n])
    return [str(fill["then"] if i in top else fill["else"]).upper() for i in range(len(rows))]


def _validate_figures(where: str, spec: dict, check, labels: set[str]) -> list[str]:
    """A figure, or several in one template: ``value`` (+ ``format``), or ``values`` + ``template``.
    ``check(where, path)`` checks each value's path."""
    errors: list[str] = []
    vals = text_values(spec)
    several = isinstance(spec.get("values"), dict)
    for name, v in vals.items():
        at = f"{where}.values[{name!r}]" if several else f"{where}.value"
        if several and name in labels:
            errors.append(f"{at}: {name!r} is a label name; call the figure something else")
        if str(v.get("format") or "").startswith("names"):  # a list's row names in one line
            errors += check(at, v.get("value"), "list")
        else:
            errors += check(at, v.get("value"))
        errors += _validate_format(f"{at}.format", v.get("format"))
        colors = v.get("colors")
        if colors is not None and (
            not isinstance(colors, dict)
            or not colors
            or any(
                k not in SIGN_COLORS or not re.fullmatch(r"[0-9A-Fa-f]{6}", str(c))
                for k, c in colors.items()
            )
        ):
            errors.append(f'{at}.colors must map up / down / zero to a colour such as "00B050"')
    template = spec.get("template", "{value}")
    if not isinstance(template, str):
        return [*errors, f"{where}.template must be text"]
    refs = _label_refs(template)
    for name in vals:
        if name not in refs:
            errors.append(f"{where}.template must contain {{{name}}}")
    bad = [k for k in refs if k not in vals and k not in labels]
    if bad:
        errors.append(f"{where}.template uses {bad}, which are neither its figures nor labels")
    return errors


def figures_text(spec: dict, get, labels: dict, lang: str = "en") -> tuple[str, list[str], dict]:
    """(the text a figure spec shows, the paths ``get`` could not find, the fill that writes it
    run by run). ``get(path)`` returns a value or _MISSING; a missing value shows as nothing."""
    shown: dict[str, str] = {}
    missing: list[str] = []
    colors: dict[str, str] = {}
    for name, v in text_values(spec).items():
        value = get(v.get("value"))
        if value is _MISSING:
            missing.append(str(v.get("value")))
            value = None
        shown[name] = format_value(value, v.get("format"), lang)
        x = _num(value) if v.get("colors") else None
        if x is not None and shown[name]:
            sign = "up" if x > 0 else "down" if x < 0 else "zero"
            if v["colors"].get(sign):
                colors[name] = str(v["colors"][sign]).upper()
    template = spec.get("template", "{value}")
    fixed = {
        m.group(0): apply_labels(m.group(0), labels, lang) for m in _LABEL_REF.finditer(template)
    }
    fill = {"template": template, "shown": shown, "fixed": fixed, "colors": colors}
    return apply_labels(template, {**labels, **shown}, lang), missing, fill


def _validate_table_data(
    where: str, data: dict, catalogue: dict | None, labels: set[str]
) -> list[str]:
    errors: list[str] = []
    if not isinstance(data.get("header_rows", 1), int) or data.get("header_rows", 1) < 0:
        errors.append(f"{where}.data.header_rows must be 0 or more")
    if "cells" in data:
        # A table of single figures: each cell names its own payload value.
        cells = data["cells"]
        if not isinstance(cells, list) or not cells:
            return [
                *errors,
                f"{where}.data.cells must list each cell with the payload value it shows",
            ]
        seen: set[tuple[int, int]] = set()
        for j, c in enumerate(cells, start=1):
            at = f"{where}.data.cells[{j}]"
            if not isinstance(c, dict) or not all(
                isinstance(c.get(k), int) and c[k] >= 1 for k in ("row", "column")
            ):
                errors.append(f"{at} needs row and column (1 is the first, header rows count)")
                continue
            if (c["row"], c["column"]) in seen:
                errors.append(f"{at}: row {c['row']}, column {c['column']} is mapped twice")
            seen.add((c["row"], c["column"]))
            errors += _validate_figures(
                at,
                c,
                lambda w, path, want="value": _check_path(w, path, catalogue, want=want),
                labels,
            )
        return errors
    rows = data.get("rows")
    errors += _check_path(f"{where}.data.rows", rows, catalogue, want="list")
    if data.get("key") is not None:
        errors += _check_field(f"{where}.data.key", rows, data["key"], catalogue)
    if data.get("key_column") is not None and (
        not isinstance(data["key_column"], int) or data["key_column"] < 1
    ):
        errors.append(f"{where}.data.key_column must be 1 or more")
    cols = data.get("columns")
    if not isinstance(cols, list) or not cols:
        errors.append(f"{where}.data.columns must list each column with the field it shows")
        return errors
    used: set[int] = set()
    for j, c in enumerate(cols, start=1):
        if not isinstance(c, dict) or not isinstance(c.get("column"), int) or c["column"] < 1:
            errors.append(f"{where}.data.columns[{j}] needs column (1 is the first column)")
            continue
        if c["column"] in used:
            errors.append(f"{where}.data.columns[{j}]: column {c['column']} is mapped twice")
        used.add(c["column"])
        if c["column"] == data.get("key_column", 1) and data.get("key") is not None:
            errors.append(
                f"{where}.data.columns[{j}]: column {c['column']} holds the row names (key_column)"
            )
        errors += _validate_figures(
            f"{where}.data.columns[{j}]",
            c,
            lambda w, f: _check_field(w, rows, f, catalogue),
            labels,
        )
    if data.get("limit") is not None and (not isinstance(data["limit"], int) or data["limit"] < 1):
        errors.append(f"{where}.data.limit must be a whole number")
    return errors


def text_values(data: dict) -> dict[str, dict[str, Any]]:
    """A text target's figures by template name: ``value`` alone, or ``values`` for several."""
    if isinstance(data.get("values"), dict):
        return {
            str(k): (v if isinstance(v, dict) else {"value": v}) for k, v in data["values"].items()
        }
    if "value" not in data and data.get("link") is not None:
        return {}  # fixed words that only carry a link ("Read the story")
    single = {"value": data.get("value"), "format": data.get("format")}
    return {
        "value": {**single, "colors": data["colors"]} if data.get("colors") is not None else single
    }


CASES = ("upper", "lower")
SIGN_COLORS = ("up", "down", "zero")


def _validate_spot(where: str, data: dict) -> list[str]:
    errors = []
    if data.get("case") is not None and data["case"] not in CASES:
        errors.append(f"{where}.data.case must be one of {CASES} (the text as the deck types it)")
    if data.get("absent") is not None and data["absent"] != "blank":
        errors.append(f"{where}.data.absent can only be \"blank\" (an empty paragraph when the row is not there)")
    if not isinstance(data.get("paragraph", 1), int) or data.get("paragraph", 1) < 1:
        errors.append(f"{where}.data.paragraph must be 1 or more")
    if data.get("run") is not None and (not isinstance(data["run"], int) or data["run"] < 1):
        errors.append(f"{where}.data.run must be 1 or more (1 is the paragraph's first run)")
    return errors


def _validate_text_data(
    where: str, data: dict, catalogue: dict | None, labels: set[str]
) -> list[str]:
    errors = _validate_spot(where, data) + _validate_figures(
        f"{where}.data",
        data,
        lambda w, path, want="value": _check_path(w, path, catalogue, want=want),
        labels,
    )
    if data.get("link") is not None:
        errors += _check_path(f"{where}.data.link", data["link"], catalogue, want="value")
    return errors


def _validate_label_data(where: str, data: dict, labels: set[str]) -> list[str]:
    errors = _validate_spot(where, data)
    template = data.get("template")
    if not isinstance(template, str) or not _label_refs(template):
        return [*errors, f"{where}.data.template must be the text with at least one label, e.g. {{period_label}}"]
    bad = [k for k in _label_refs(template) if k not in labels]
    if bad:
        errors.append(f"{where}.data.template uses unknown label(s) {bad}; labels are {', '.join(sorted(labels))}")
    return errors


def _validate_narrative_data(where: str, data: dict, sections: set[str] | None) -> list[str]:
    errors = []
    sec = data.get("section")
    if not isinstance(sec, str) or not sec:
        errors.append(f"{where}.data.section must name the brief section it writes")
    elif sections is not None and sec not in sections:
        errors.append(f"{where}.data.section {sec!r} is not a section of the brief ({', '.join(sorted(sections))})")
    if not isinstance(data.get("from_paragraph", 1), int) or data.get("from_paragraph", 1) < 1:
        errors.append(f"{where}.data.from_paragraph must be 1 or more")
    return errors


# ---------------------------------------------------------------------------
# Number formats (what the deck shows; the payload's value is never changed)
# ---------------------------------------------------------------------------

_FORMATS = (
    "int",
    "dec1",
    "dec2",
    "pct0",
    "pct1",
    "pct2",
    "signed_int",
    "signed_dec1",
    "signed_pct0",
    "signed_pct1",
    "abbr",
    "abbr_lower",
    "millions1",
    "text",
    "week",
    "names",  # also names:N
)


def _half_up(x: float, places: int) -> Decimal:
    """Rounded the way a reader rounds (16.45 -> 16.5, 1234.5 -> 1,235), not to even."""
    return Decimal(repr(x)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)


def _abbr(x: float, lower: bool = False) -> str:
    sign = "-" if x < 0 else ""
    x = abs(x)
    steps = ((1e9, "bn" if lower else "B"), (1e6, "m" if lower else "M"), (1e3, "k" if lower else "K"))
    for i, (limit, suffix) in enumerate(steps):
        if x >= limit:
            v = float(_half_up(x / limit, 1 if x / limit < 100 else 0))
            if v >= 1000 and i > 0:  # 999,950 is 1M, not 1000K
                limit, suffix = steps[i - 1]
                v = float(_half_up(x / limit, 1))
            s = f"{v:.1f}".rstrip("0").rstrip(".") if v < 100 else f"{v:.0f}"
            return f"{sign}{s}{suffix}"
    return f"{sign}{_half_up(x, 0):,.0f}"


def _as_date(value: Any) -> date | None:
    """A payload date: a day (2026-08-14, or a timestamp) or a month bucket (2026-08)."""
    if isinstance(value, date):
        return value
    text = str(value)
    try:
        if re.fullmatch(r"\d{4}-\d{2}", text):
            return date(int(text[:4]), int(text[5:]), 1)
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def format_value(value: Any, spec: Any = None, lang: str = "en") -> str:
    """The text a value shows as. ``spec`` is one of _FORMATS or 'date:<strftime>'."""
    if spec is not None and not isinstance(spec, str):
        raise MapError(f"format must be text, one of {', '.join(_FORMATS)} or date:<pattern>")
    if spec and spec.startswith("date:"):
        if value is None:
            return ""
        d = _as_date(value)
        if d is None:
            return str(value)
        return _strftime(d, spec[5:], lang)
    names = re.fullmatch(r"names(?::([1-9][0-9]?))?", spec or "")
    if names:
        # A list's row names in one line (Online News, X, Reddit); names:5 keeps the first five
        # and counts the rest (+ 3 more).
        if not isinstance(value, list):
            return "" if value is None else str(value)
        shown = [
            str(r["name"]) for r in value if isinstance(r, dict) and r.get("name") not in (None, "")
        ]
        n = int(names.group(1) or len(shown) or 1)
        rest = len(shown) - n
        more = (f" + {rest} more" if lang == "en" else f" +{rest}") if rest > 0 else ""
        return ", ".join(shown[:n]) + more
    if spec is not None and spec not in _FORMATS:
        raise MapError(f"unknown format {spec!r}; use one of {', '.join(_FORMATS)} or date:<pattern>")
    if value is None:
        return ""
    if spec == "week":
        # A week's first day as the week it starts: Nov 2–8, Oct 26 – Nov 1.
        d = _as_date(value)
        if d is None:
            return str(value)
        e = d + timedelta(days=6)
        a, b = _month(d, lang, True), _month(e, lang, True)
        if lang == "en":
            return f"{a} {d.day}–{e.day}" if a == b else f"{a} {d.day} – {b} {e.day}"
        return f"{d.day}–{e.day} {a}" if a == b else f"{d.day} {a} – {e.day} {b}"
    if spec == "text" or isinstance(value, bool) or not isinstance(value, (int, float)):
        return str(value)
    x = float(value)
    if not math.isfinite(x):
        return ""
    if spec is None:
        return f"{int(x):,}" if x == int(x) else f"{x:,.1f}"
    signed = spec.startswith("signed_")
    base = spec[7:] if signed else spec
    if base == "int":
        s = f"{_half_up(x, 0):,.0f}"
    elif base in ("dec1", "dec2"):
        s = f"{_half_up(x, int(base[-1])):,.{base[-1]}f}"
    elif base.startswith("pct"):
        places = int(base[-1])
        s = f"{_half_up(x, places):,.{places}f}%"
        if not signed and 0 < x and not re.search(r"[1-9]", s):
            s = f"<{10 ** -places:g}%"  # a share above 0 never shows as 0%: <1%, <0.1%
    elif base in ("abbr", "abbr_lower"):
        s = _abbr(x, lower=base == "abbr_lower")
    elif base == "millions1":
        s = f"{_half_up(x / 1e6, 1):,.1f}m"  # a tile that always reads in millions: 0.6m, 12.4m
    else:
        s = str(value)
    if s.startswith("-") and not re.search(r"[1-9]", s):
        s = s[1:]  # -0.4 shown as an int is 0, not -0
    if signed and x > 0 and re.search(r"[1-9]", s):
        s = "+" + s
    return s


def apply_labels(text: str, labels: dict[str, Any], lang: str = "en") -> str:
    """``{period_label}``, ``{period_end:%-d %B %Y}`` and the like, filled from the run's labels."""

    def one(m: re.Match) -> str:
        key, fmt = m.group(1), m.group(2)
        if key not in labels:
            return m.group(0)
        value = labels[key]
        if fmt and isinstance(value, date):
            return _strftime(value, fmt, lang)
        if isinstance(value, date):
            return f"{value.day} {_month(value, lang)} {value.year}"
        return str(value)

    return _LABEL_REF.sub(one, text)


# ---------------------------------------------------------------------------
# Reading payload values
# ---------------------------------------------------------------------------

_MISSING = object()


_ROW_INDEX = re.compile(r"(.+)\.(\d+)\.(.+)")
_ROW_KEY = re.compile(r"([^\[\]]+)\[([^\[\]]+)\]\.(.+)")


def row_ref(path: Any) -> tuple[str, int | str, str] | None:
    """(list, row, field) for one field of one row: ``list.0.field`` (by position) or
    ``list[Name].field`` (the row whose name, or date, is Name)."""
    text = str(path or "")
    m = _ROW_KEY.fullmatch(text)
    if m:
        return m.group(1), m.group(2).strip(), m.group(3)
    m = _ROW_INDEX.fullmatch(text)
    if m:
        return m.group(1), int(m.group(2)), m.group(3)
    return None


def _row_named(rows: list[Any], key: str) -> dict | None:
    want = _norm(key)
    for r in rows:
        if isinstance(r, dict) and any(
            r.get(f) is not None and _norm(r[f]) == want for f in ("name", "date")
        ):
            return r
    return None


_HIGHEST = re.compile(r"highest ([A-Za-z_][A-Za-z0-9_.]*)(?: (\d+))?")


def _row_highest(rows: list[Any], key: str) -> dict | None:
    """``highest negative_pct`` (or ``highest negative_pct 2``): the row ranked first (or nth) on a field."""
    m = _HIGHEST.fullmatch(key.strip())
    if not m:
        return None
    field, n = m.group(1), int(m.group(2) or 1)
    ranked = sorted(
        (r for r in rows if isinstance(r, dict) and _num(row_value(r, field)) is not None),
        key=lambda r: -(_num(row_value(r, field)) or 0),
    )
    return ranked[n - 1] if 0 < n <= len(ranked) else None


def resolve_path(payload: dict[str, Any], path: str) -> Any:
    ref = _ROW_KEY.fullmatch(str(path or ""))
    if ref:
        rows = resolve_path(payload, ref.group(1))
        row = None
        if isinstance(rows, list):
            row = _row_named(rows, ref.group(2)) or _row_highest(rows, ref.group(2))
        return _MISSING if row is None else row_value(row, ref.group(3))
    obj: Any = payload
    for part in path.split("."):
        if isinstance(obj, dict) and part in obj:
            obj = obj[part]
        elif isinstance(obj, list) and part.isdigit() and int(part) < len(obj):
            obj = obj[int(part)]
        else:
            return _MISSING
    return obj


def row_value(row: dict[str, Any], field: str) -> Any:
    obj: Any = row
    for part in field.split("."):
        if isinstance(obj, dict) and part in obj:
            obj = obj[part]
        else:
            return _MISSING
    return obj


def _num(value: Any) -> float | None:
    if isinstance(value, bool) or value is None or value is _MISSING:
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else None
    return None


def _is_dropped(path: str | None, dropped: set[str]) -> bool:
    return bool(path) and any(path == d or path.startswith((d + ".", d + "[")) for d in dropped)


def empty_slot(target: dict, labels: dict, dropped: set[str]) -> str | None:
    """Why ``target`` is emptied this run, or None: something it ``needs`` (an output, or a
    label from a template's answer) was left out, as when an optional topic slot is empty.
    A bundled deck's row for that slot is then blanked rather than left showing last
    period's (or the sample's) words."""
    needs = target.get("needs")
    for n in [needs] if isinstance(needs, str) else needs or []:
        if "." in n and _is_dropped(n, dropped):
            return f"{n} was left out of this run (its template slot is empty)"
        if "." not in n and not str(labels.get(n) or "").strip():
            return f"{{{n}}} was left empty"
    return None


def blank_target(shape, target: dict) -> None:
    """Empty the words a target writes, keeping each run's formatting for a later run."""
    data = target.get("data") or {}
    paragraphs = list(shape.text_frame.paragraphs)
    if target["kind"] == "narrative":
        chosen = paragraphs[int(data.get("from_paragraph", 1)) - 1 :]
    else:
        chosen = [paragraphs[int(data.get("paragraph", 1)) - 1]]
    for p in chosen:
        runs = list(p.runs)
        if data.get("run") and target["kind"] != "narrative":
            runs = runs[int(data["run"]) - 1 : int(data["run"])]
        for r in runs:  # every run stays, empty, so its formatting is there next time
            r.text = ""


def _without(mp: dict, ids: set[str]) -> dict:
    return {**mp, "targets": [t for t in mp["targets"] if t["id"] not in ids]}


# ---------------------------------------------------------------------------
# Matching the map to the deck (the deck check)
# ---------------------------------------------------------------------------


def _find_slides(slides: list[dict], target: dict) -> tuple[list[dict], str | None]:
    """Candidate slides for a target, best first, and a note when the slide is not where the map says."""
    want = target["slide"]
    number, title = want["number"], want.get("title")
    if title:
        by_title = [s for s in slides if _norm(s["title"]) == _norm(title)]
        if len(by_title) == 1:
            s = by_title[0]
            note = None if s["number"] == number else f'slide "{title}" is now slide {s["number"]} (was {number})'
            return by_title, note
        if len(by_title) > 1:
            by_title.sort(key=lambda s: (s["number"] != number, abs(s["number"] - number)))
            return by_title, None
        slot = next((s for s in slides if s["number"] == number), None)
        return ([slot] if slot else []), "title"
    slot = next((s for s in slides if s["number"] == number), None)
    return ([slot] if slot else []), None


def _template_pattern(template: str) -> str:
    pattern = re.escape(template)
    return re.sub(r"\\\{[A-Za-z][A-Za-z0-9_]*(?::[^{}]*)?\\\}", ".*?", pattern)


def _pick_text(pick: dict) -> str:
    """How a map table names a series' highlighted points: top 4, all but the top 2 by negative_pct."""
    by = f" by {pick['by']}" if pick.get("by") else ""
    if "top" in pick:
        return f"(top {pick['top']}{by} only)"
    return f"(all but the top {pick.get('except_top')}{by})"


def _same_series(mapped: str, name: str) -> bool:
    """A map's series name fits a chart's: the same, or a period-named one ({prior_label} …) that fits."""
    if mapped == name:
        return True
    return bool(_label_refs(mapped)) and re.fullmatch(_template_pattern(mapped), name or "", re.S) is not None


def _spot_text(shape: dict, data: dict) -> tuple[str | None, str | None]:
    """(the text a text or label target writes now, a problem) for paragraph/run in the inventory."""
    n = int(data.get("paragraph", 1))
    if len(shape.get("paragraphs") or []) < n:
        return None, f"it has {len(shape.get('paragraphs') or [])} paragraph(s), and the map writes paragraph {n}"
    run = data.get("run")
    if run is not None:
        runs = (shape.get("runs") or [])[n - 1] if n - 1 < len(shape.get("runs") or []) else 0
        if runs < run:
            return None, f"paragraph {n} has {runs} run(s), and the map writes run {run}"
        return None, None  # a run's own text is not in the inventory: the paragraph holds it
    return shape["paragraphs"][n - 1], None


def _fingerprint_problems(target: dict, shape: dict) -> list[str]:
    expect = target.get("expect") or {}
    out: list[str] = []
    kind = target["kind"]
    want = "text" if kind in ("label", "narrative") else kind
    if kind == "needs_data":
        return []
    if shape["kind"] != want:
        return [f"it is a {shape['kind']} shape now, not a {want}"]
    data = target.get("data") or {}
    if kind == "chart":
        if expect.get("chart_type") and expect["chart_type"] != shape["chart_type"]:
            out.append(f"the chart type is {shape['chart_type']}, not {expect['chart_type']}")
        mapped = [s["series"] for s in data.get("series") or []]
        if not mapped and "points" in data:
            mapped = sorted({n for p in data["points"] for n in (p.get("values") or {})})
            mapped += [n for n in data.get("manual") or [] if isinstance(n, str)]
        if mapped:
            have = shape["series"]
            lost = [n for n in mapped if not any(_same_series(n, h) for h in have)]
            if lost:
                out.append(f"series {lost} are not in the chart, which has {have}")
            elif len(have) != len(set(mapped)) and (target.get("policy") or {}).get("rows") != "template_order":
                extra = [n for n in have if not any(_same_series(m, n) for m in mapped)]
                if extra:
                    out.append(f"the chart has series the map does not fill: {extra}")
        if any(t in shape["chart_type"] for t in UNSUPPORTED_CHARTS):
            out.append(f"{shape['chart_type']} charts are not supported")
    elif kind == "table":
        placed = data.get("columns") or data.get("cells") or []
        need_cols = max((c.get("column", 0) for c in placed if isinstance(c, dict)), default=0)
        need_rows = max(
            (c.get("row", 0) for c in data.get("cells") or [] if isinstance(c, dict)), default=0
        )
        if shape["rows"] < need_rows:
            out.append(f"the table has {shape['rows']} rows, and the map fills row {need_rows}")
        if shape["cols"] < need_cols:
            out.append(f"the table has {shape['cols']} columns, and the map fills column {need_cols}")
        if expect.get("cols") and expect["cols"] != shape["cols"]:
            out.append(f"the table has {shape['cols']} columns, not {expect['cols']}")
        if (
            expect.get("header")
            and shape["cells"]
            and [_norm(x) for x in shape["cells"][0]] != [_norm(x) for x in expect["header"]]
        ):
            out.append(f"the header row reads {shape['cells'][0]}, not {expect['header']}")
        if "cells" not in data and shape["rows"] <= int(data.get("header_rows", 1)):
            out.append("the table has no rows below its header")
    elif kind in ("text", "label"):
        current, problem = _spot_text(shape, data)
        if problem:
            out.append(problem)
        elif current is not None:
            template = data.get("template", "{value}")
            n = int(data.get("paragraph", 1))
            flags = re.S | (re.I if data.get("case") else 0)
            blank_ok = data.get("absent") == "blank" and not current.strip()
            if not blank_ok and not re.fullmatch(_template_pattern(template), current, flags=flags):
                out.append(f'paragraph {n} reads "{current}", which does not fit "{template}"')
            elif (
                kind == "text"
                and template == "{value}"
                and current
                and not re.search(r"\d", current)
                and data.get("format") != "text"
                and not row_ref(data.get("value"))
            ):
                out.append(f'paragraph {n} reads "{current}", which has no figure in it')
    elif kind == "narrative":
        n = int(data.get("from_paragraph", 1))
        if len(shape.get("paragraphs") or []) < n:
            out.append(
                f"it has {len(shape.get('paragraphs') or [])} paragraph(s); the text starts at paragraph {n}"
            )
    return out


def _score(target: dict, shape: dict) -> int:
    want_kind = "text" if target["kind"] in ("label", "narrative") else target["kind"]
    if shape["kind"] != want_kind:
        return -1
    expect = target.get("expect") or {}
    want = target.get("shape") or {}
    score = 0
    if want.get("id") is not None and shape["id"] == want["id"]:
        score += 2
    pos = want.get("position")
    if isinstance(pos, dict):
        if (
            abs(shape["left"] - pos.get("left", 0)) <= POSITION_TOLERANCE
            and abs(shape["top"] - pos.get("top", 0)) <= POSITION_TOLERANCE
        ):
            score += 3
    if target["kind"] == "chart":
        if expect.get("chart_type") == shape["chart_type"]:
            score += 3
        if expect.get("series") and expect["series"] == shape["series"]:
            score += 4
        elif expect.get("series") and len(expect["series"]) == len(shape["series"]):
            score += 1
    elif target["kind"] == "table":
        if expect.get("cols") == shape["cols"]:
            score += 2
        if (
            expect.get("header")
            and shape["cells"]
            and [_norm(x) for x in shape["cells"][0]] == [_norm(x) for x in expect["header"]]
        ):
            score += 4
    elif not _fingerprint_problems(target, shape):
        score += 2
    return score


def _label(shape: dict) -> str:
    if shape["kind"] == "chart":
        return f'"{shape["name"]}" ({shape["chart_type"]}, series {shape["series"]})'
    if shape["kind"] == "table":
        return f'"{shape["name"]}" ({shape["rows"]}x{shape["cols"]} table)'
    return f'"{shape["name"]}"'


def match_target(slides: list[dict], target: dict) -> dict[str, Any]:
    """Where a map target is in this deck: a state, the shape, and a plain sentence."""
    tid, what = target["id"], target["what"]
    want_name = target["shape"]["name"]
    want_title = target["slide"].get("title")
    want_kind = "text" if target["kind"] in ("label", "narrative") else target["kind"]
    where = f"slide {target['slide']['number']}" + (f' "{want_title}"' if want_title else "")
    res: dict[str, Any] = {"id": tid, "what": what, "kind": target["kind"], "state": STATE_MISSING, "notes": []}
    if target["kind"] == "needs_data":
        res.update(
            state=STATE_NEEDS_DATA,
            slide=target["slide"]["number"],
            message=f"{what} on {where}: its data is not in this report's payload "
            f"({target.get('note', '').strip()}). It is left as it is.",
        )
        return res
    candidates, slide_note = _find_slides(slides, target)
    if not candidates:
        res["message"] = f"{what}: {where} is not in this deck (it has {len(slides)} slides)."
        return res
    title_changed = slide_note == "title"
    if slide_note and not title_changed:
        res["notes"].append(slide_note)
    for slide in candidates:
        named = [s for s in slide["shapes"] if s["name"] == want_name]
        if len(named) > 1:
            by_id = [s for s in named if s["id"] == target["shape"].get("id")]
            if len(by_id) == 1:
                named = by_id
            else:
                res.update(
                    state=STATE_AMBIGUOUS,
                    slide=slide["number"],
                    options=[s["id"] for s in named],
                    message=f'{what} on slide {slide["number"]}: {len(named)} shapes are called "{want_name}", '
                    "so it is not clear which to update.",
                )
                return res
        if len(named) == 1:
            shape = named[0]
            problems = _fingerprint_problems(target, shape)
            res.update(slide=slide["number"], shape=shape["name"], shape_id=shape["id"])
            if problems:
                res.update(
                    state=STATE_CHANGED,
                    problems=problems,
                    message=f'{what} on slide {slide["number"]} ("{shape["name"]}") has changed: '
                    + "; ".join(problems)
                    + ".",
                )
                return res
            if title_changed:
                if shape["id"] != target["shape"].get("id"):
                    res.update(
                        state=STATE_RENAMED,
                        suggestion={"slide": slide["number"], "shape": shape["name"], "id": shape["id"]},
                        message=f'{what}: no slide is titled "{want_title}" any more. Slide {slide["number"]} '
                        f'(now "{slide["title"] or "no title"}") has {_label(shape)}, which fits. Use it?',
                    )
                    return res
                res["notes"].append(
                    f'slide {slide["number"]}\'s title now reads "{slide["title"] or "no title"}" '
                    f'(the map says "{want_title}"); the {want_kind} itself is unchanged'
                )
            res["state"] = STATE_MOVED if slide_note and not title_changed else STATE_FOUND
            res["message"] = f'{what}: slide {slide["number"]}, "{shape["name"]}".'
            return res
    # Not on the slide the map names: the same shape (name, id and fingerprint) on exactly one other slide.
    elsewhere = [
        (s, d)
        for s in slides
        if s not in candidates
        for d in s["shapes"]
        if d["name"] == want_name and d["id"] == target["shape"].get("id") and not _fingerprint_problems(target, d)
    ]
    if len(elsewhere) == 1:
        slide, shape = elsewhere[0]
        res.update(
            state=STATE_RENAMED,
            slide=slide["number"],
            suggestion={"slide": slide["number"], "shape": shape["name"], "id": shape["id"]},
            message=f"{what}: not on {where} any more, but slide {slide['number']} "
            f'("{slide["title"] or "no title"}") has {_label(shape)}, the same shape. Slides were probably '
            "added, removed or reordered. Use it?",
        )
        return res
    # The name is gone: is there exactly one shape that fits?
    slide = candidates[0]
    scored = sorted(((_score(target, s), s) for s in slide["shapes"] if s["kind"] == want_kind), key=lambda x: -x[0])
    fitting = [(sc, s) for sc, s in scored if sc >= 0 and not _fingerprint_problems(target, s)]
    if want_kind == "text":
        fitting = [(sc, s) for sc, s in fitting if sc >= 4]  # a text shape needs its old place as well
    if len(fitting) == 1 or (len(fitting) > 1 and fitting[0][0] > fitting[1][0]):
        shape = fitting[0][1]
        why = []
        if target["kind"] == "chart":
            why.append(f"same type and series ({shape['chart_type']}, {shape['series']})")
        if target["kind"] == "table":
            why.append("same columns and header row")
        pos = (target.get("shape") or {}).get("position")
        if (
            isinstance(pos, dict)
            and abs(shape["left"] - pos.get("left", 0)) <= POSITION_TOLERANCE
            and abs(shape["top"] - pos.get("top", 0)) <= POSITION_TOLERANCE
        ):
            why.append("same place on the slide")
        res.update(
            state=STATE_RENAMED,
            slide=slide["number"],
            suggestion={"slide": slide["number"], "shape": shape["name"], "id": shape["id"]},
            message=f'{what} on slide {slide["number"]}: "{want_name}" is gone, probably because the '
            f"{want_kind} was replaced or renamed. "
            f'"{shape["name"]}" fits ({"; ".join(why) or "the closest match"}). Use it?',
        )
        return res
    if len(fitting) > 1:
        res.update(
            state=STATE_AMBIGUOUS,
            slide=slide["number"],
            options=[s["id"] for _, s in fitting],
            message=f'{what} on slide {slide["number"]}: "{want_name}" is gone and '
            f"{len(fitting)} {want_kind}s fit: " + ", ".join(_label(s) for _, s in fitting) + ".",
        )
        return res
    closest = [s for sc, s in scored if sc >= 0][:2]
    hint = (
        (" Closest: " + "; ".join(_label(s) + " — " + "; ".join(_fingerprint_problems(target, s)) for s in closest) + ".")
        if closest
        else ""
    )
    res.update(
        slide=slide["number"],
        message=f'{what}: there is no {want_kind} called "{want_name}" on slide '
        f"{slide['number']} and none that fits.{hint}",
    )
    return res


def deck_check(slides: list[dict], mp: dict) -> list[dict[str, Any]]:
    return [match_target(slides, t) for t in mp["targets"]]


STATE_HEADINGS = (
    (STATE_RENAMED, "Renamed or replaced (a shape fits; needs your OK)"),
    (STATE_CHANGED, "Changed (found, but it no longer looks like the map says)"),
    (STATE_AMBIGUOUS, "Ambiguous (more than one shape fits)"),
    (STATE_MISSING, "Missing (nothing on the slide fits)"),
    (STATE_NEEDS_DATA, "Not in the payload (left as they are)"),
    (STATE_SKIPPED, "Skipped (your choice)"),
)


def check_lines(results: list[dict]) -> list[str]:
    groups: dict[str, list[dict]] = {}
    for r in results:
        groups.setdefault(r["state"], []).append(r)
    sure = [r for r in results if r["state"] in SURE]
    out = [f"Sure: {len(sure)} of {len(results)}"]
    for r in sure:
        if r["notes"]:
            out.append(f"  - {r['id']}: {r['message']} ({'; '.join(r['notes'])})")
    for state, heading in STATE_HEADINGS:
        if state in groups:
            out.append(f"{heading}: {len(groups[state])}")
            for r in groups[state]:
                out.append(f"  - {r['id']}: {r['message']}")
    return out


# ---------------------------------------------------------------------------
# Building what each target will show, from the payload
# ---------------------------------------------------------------------------


def _rows(payload: dict, data: dict) -> tuple[list[dict] | None, str | None]:
    rows = resolve_path(payload, data["rows"])
    if rows is _MISSING:
        return None, f"the payload has no {data['rows']}"
    if not isinstance(rows, list):
        return None, f"{data['rows']} is not a list of rows"
    rows = [r for r in rows if isinstance(r, dict)]
    if data.get("limit"):
        rows = rows[: data["limit"]]
    return rows, None


def plan_chart(payload: dict, target: dict, labels: dict, dropped: set[str], lang: str = "en") -> dict[str, Any]:
    """{"categories": [...], "values": {series name: [...]}} or {"error": ...}."""
    data = target["data"]
    scale = data.get("scale")

    def scaled(v: float | None) -> float | None:
        return v * scale if scale and v is not None else v

    if "points" in data:
        cats: list[str] = []
        values: dict[str, list[Any]] = {}
        names = list(dict.fromkeys(n for p in data["points"] for n in p["values"]))
        skipped: list[str] = []
        no_row: list[str] = []
        absent_value = None if (target.get("policy") or {}).get("absent") == "blank" else 0
        fills: list[str | None] = []
        keep_place = data.get("dropped") == "blank"
        for p in data["points"]:
            if all(_is_dropped(path, dropped) for path in p["values"].values()):
                skipped.append(apply_labels(p["category"], labels, lang))
                if keep_place:
                    cats.append("")
                    for n in names:
                        values.setdefault(n, []).append(None)
                    fills.append(None)
                continue
            cats.append(apply_labels(p["category"], labels, lang))
            fills.append(point_fill(p.get("fill"), payload))
            for n in names:
                path = p["values"].get(n)
                v = resolve_path(payload, path) if path and not _is_dropped(path, dropped) else None
                if v is _MISSING:
                    if not _row_path(path, payload):
                        return {"error": f"the payload has no {path}"}
                    no_row.append(path)
                    v = absent_value
                if isinstance(v, dict) and "value" in v:
                    v = v["value"]
                values.setdefault(n, []).append(scaled(_num(v)))
        if not any(cats):
            return {"error": "every point's data was left out of this run", "empty": True}
        out = {"categories": cats, "values": values, "date_categories": False, "skipped": skipped}
        if any(fills):
            out["fills"] = fills
        return {**out, "no_row": no_row} if no_row else out
    if _is_dropped(data["rows"], dropped):
        return {"error": f"{data['rows']} was left out of this run (its template slot is empty)", "empty": True}
    rows, err = _rows(payload, data)
    if err:
        return {"error": err}
    if not rows:
        return {"error": f"{data['rows']} is empty for this period", "empty": True}
    cats = []
    missing: set[str] = set()
    for r in rows:
        v = row_value(r, data["category"])
        if v is _MISSING:
            missing.add(data["category"])
            v = ""
        cats.append(v)
    values = {}
    templates: dict[str, str] = {}
    for s in data["series"]:
        if s.get("manual"):
            continue
        name = s["series"]
        if _label_refs(name):
            # A series named for the period ("Oct 1–14 daily average") takes this run's name.
            name = apply_labels(name, labels, lang)
            templates[name] = s["series"]
        if s.get("constant") is not None:
            # One figure on every category: a baseline average drawn as a flat line.
            v = resolve_path(payload, s["constant"])
            if v is _MISSING:
                return {"error": f"the payload has no {s['constant']}"}
            if isinstance(v, dict) and "value" in v:
                v = v["value"]
            values[name] = [scaled(_num(v))] * len(rows)
            continue
        source = rows
        if s.get("rows"):
            # A series from a list of its own (social reach beside traditional), lined up
            # with the chart's rows by category; a category it lacks is left empty.
            if _is_dropped(s["rows"], dropped):
                values[s["series"]] = [None] * len(rows)
                continue
            own, err = _rows(payload, {"rows": s["rows"]})
            if err:
                return {"error": err}
            by_cat = {str(row_value(o, data["category"])): o for o in own}
            source = [by_cat.get(str(c), {}) for c in cats]
        pick = s.get("pick")
        keep: set[int] | None = None
        if pick:
            # Highlighted points (the busiest days, the most negative tags) in a series of their
            # own: "top" keeps the n highest rows, "except_top" the others; the rest show 0.
            by = pick.get("by") or s["value"]
            n = pick.get("top") or pick.get("except_top")
            ranked = sorted(
                (i for i, r in enumerate(source) if r and _num(row_value(r, by)) is not None),
                key=lambda i: -(_num(row_value(source[i], by)) or 0),
            )
            top = set(ranked[:n])
            keep = top if "top" in pick else set(range(len(source))) - top
        col = []
        for r in source:
            if not r:
                col.append(None)
                continue
            v = row_value(r, s["value"])
            if v is _MISSING:
                if not s["value"].split(".", 1)[0].startswith("by_"):
                    missing.add(s["value"])
                v = 0 if s["value"].startswith("by_") else None
            col.append(scaled(_num(v)) if keep is None or len(col) in keep else 0)
        values[name] = col
    if missing:
        return {"error": f"rows of {data['rows']} have no {', '.join(sorted(missing))}"}
    fmt = data.get("category_format")
    is_dates = data["category"] == "date" and all(re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(c)) for c in cats)
    if fmt:
        cats = [format_value(c, fmt, lang) for c in cats]
        is_dates = False
    first_value = next((s["value"] for s in data["series"] if s.get("value")), "value")
    fills: list[str | None] = rows_fill(data["fill"], rows, first_value) if data.get("fill") else []
    pad = int(data.get("pad") or 0)
    if len(cats) < pad:
        # The chart keeps its places (bars beside a table's rows): the spare ones stay empty.
        extra = pad - len(cats)
        cats = [*cats, *[""] * extra]
        values = {k: [*v, *[None] * extra] for k, v in values.items()}
        fills = [*fills, *[None] * extra] if fills else fills
        is_dates = False
    if data.get("reverse"):
        # A bar chart that draws its first category at the bottom lists the top entry last.
        cats = cats[::-1]
        values = {k: v[::-1] for k, v in values.items()}
        fills = fills[::-1]
    out = {"categories": [str(c) for c in cats], "values": values, "date_categories": is_dates}
    if any(fills):
        out["fills"] = fills
    return {**out, "series_templates": templates} if templates else out


def plan_table(
    payload: dict, target: dict, dropped: set[str], lang: str = "en", labels: dict | None = None
) -> dict:
    data = target["data"]
    labels = labels or {}
    if "cells" in data:
        cells = []
        no_row: list[str] = []
        for c in data["cells"]:
            paths = [v.get("value") for v in text_values(c).values()]
            if any(_is_dropped(p, dropped) for p in paths):
                no_row += [p for p in paths if _is_dropped(p, dropped)]
                cells.append({"row": c["row"], "column": c["column"], "text": ""})
                continue
            text, missing, fill = figures_text(
                c, lambda path: resolve_path(payload, path), labels, lang
            )
            gone = [m for m in missing if not _row_path(m, payload)]
            if gone:
                return {"error": f"the payload has no {', '.join(gone)}"}
            no_row += missing
            cell = {"row": c["row"], "column": c["column"], "text": "" if missing else text}
            cells.append(cell if missing else {**cell, "fill": fill})
        return {"cells": cells, **({"no_row": no_row} if no_row else {})}
    if _is_dropped(data["rows"], dropped):
        return {"error": f"{data['rows']} was left out of this run (its template slot is empty)", "empty": True}
    rows, err = _rows(payload, data)
    if err:
        return {"error": err}
    out_rows = []
    fills = []
    keys = []
    missing: set[str] = set()
    key = data.get("key", "name")
    for r in rows:
        cells = {}
        row_fills = {}
        for c in data["columns"]:
            text, gone, fill = figures_text(c, lambda f, r=r: row_value(r, f), labels, lang)
            missing.update(gone)
            cells[c["column"]] = text
            row_fills[c["column"]] = fill
        out_rows.append(cells)
        fills.append(row_fills)
        k = row_value(r, key)
        keys.append("" if k is _MISSING else str(k))
    if missing:
        return {"error": f"rows of {data['rows']} have no {', '.join(sorted(missing))}"}
    return {
        "rows": out_rows,
        "fills": fills,
        "keys": keys,
        **({"empty": True} if not out_rows else {}),
    }


def plan_text(payload: dict, target: dict, labels: dict, dropped: set[str], lang: str = "en") -> dict[str, Any]:
    data = target["data"]
    shown: dict[str, str] = {}
    for name, spec in text_values(data).items():
        path = spec.get("value")
        if _is_dropped(path, dropped):
            return {"error": f"{path} was left out of this run (its template slot is empty)", "empty": True}
        v = resolve_path(payload, path)
        if v is _MISSING:
            if data.get("absent") == "blank" and _row_path(path, payload):
                return {"text": "", "blank": f"{path} has no row this period"}
            return {"error": f"the payload has no {path}"}
        if isinstance(v, (dict, list)) and not (
            isinstance(v, list) and str(spec.get("format") or "").startswith("names")
        ):
            return {"error": f"{path} is not a single value"}
        shown[name] = format_value(v, spec.get("format"), lang)
    text = _cased(apply_labels(data.get("template", "{value}"), {**labels, **shown}, lang), data)
    link: dict[str, Any] = {}
    if data.get("link") is not None:
        # The words' hyperlink follows the row ("Read the story" opens this period's story).
        url = resolve_path(payload, data["link"])
        if url is _MISSING or not url:
            if data.get("absent") == "blank" and _row_path(data["link"], payload):
                return {"text": "", "blank": f"{data['link']} has no row this period", "link": None}
            return {"error": f"the payload has no {data['link']}"}
        link = {"link": str(url)}
    if data.get("case") or data.get("run"):
        return {"text": text, **link}
    _, _, fill = figures_text(data, lambda path: resolve_path(payload, path), labels, lang)
    return {"text": text, "fill": fill, **link}


def _row_path(path: Any, payload: dict) -> bool:
    """True when ``path`` is a field of a row the payload's list does not have this period
    (past its end, or no row of that name)."""
    ref = row_ref(path)
    rows = resolve_path(payload, ref[0]) if ref else _MISSING
    if not isinstance(rows, list):
        return False
    if isinstance(ref[1], int):
        return ref[1] >= len(rows)
    return _row_named(rows, ref[1]) is None


def _cased(text: str, data: dict) -> str:
    case = data.get("case")
    return text.upper() if case == "upper" else text.lower() if case == "lower" else text


def plan_label(target: dict, labels: dict, lang: str = "en") -> dict[str, Any]:
    text = apply_labels(target["data"]["template"], labels, lang)
    left = _label_refs(text)
    if left:
        return {"error": f"no value for {left} in this run"}
    return {"text": _cased(text, target["data"])}


def plan_target(payload: dict, target: dict, labels: dict, dropped: set[str], lang: str = "en") -> dict[str, Any]:
    kind = target["kind"]
    if kind == "chart":
        return plan_chart(payload, target, labels, dropped, lang)
    if kind == "table":
        return plan_table(payload, target, dropped, lang, labels)
    if kind == "text":
        return plan_text(payload, target, labels, dropped, lang)
    if kind == "label":
        return plan_label(target, labels, lang)
    return {"error": "no data"}


# ---------------------------------------------------------------------------
# Writing: charts
# ---------------------------------------------------------------------------


def _shape_by_id(slide, shape_id: int):
    for _, shape in _iter_shapes(slide.shapes):
        if shape.shape_id == shape_id:
            return shape
    return None


def _ser_dpts(ser) -> dict[int, Any]:
    out = {}
    for dpt in ser.findall(_c("dPt")):
        idx = dpt.find(_c("idx"))
        if idx is not None:
            out[int(idx.get("val"))] = dpt
    return out


def _axis_bounds(space) -> list[tuple[Any, Any]]:
    out = []
    for ax in space.findall(f".//{_c('valAx')}"):
        scaling = ax.find(_c("scaling"))
        if scaling is not None:
            out.append((ax, scaling))
    return out


def _snapshot(shape) -> dict[str, Any]:
    """What a failed write must put back: the shape's XML and, for a chart, its part and workbook."""
    snap: dict[str, Any] = {"element": copy.deepcopy(shape._element)}
    if getattr(shape, "has_chart", False) and shape.has_chart:
        part = shape.chart.part
        snap["chart_element"] = copy.deepcopy(part._element)
        xlsx = part.chart_workbook.xlsx_part
        snap["xlsx"] = (xlsx, xlsx.blob) if xlsx is not None else None
    return snap


def _restore(shape, snap: dict[str, Any]) -> None:
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.replace(el, snap["element"])
    if "chart_element" in snap:
        part = shape.chart.part
        part._element = snap["chart_element"]
        if snap["xlsx"] is not None:
            xlsx, blob = snap["xlsx"]
            xlsx._blob = blob


FILL_OPS = {">": lambda a, b: a > b, ">=": lambda a, b: a >= b, "<": lambda a, b: a < b, "<=": lambda a, b: a <= b}


def _without_dropped_points(mp: dict, dropped: set[str]) -> dict:
    """The map with each points chart's points for an empty template slot left out (for checking)."""
    if not dropped:
        return mp
    out = copy.deepcopy(mp)
    for t in out.get("targets") or []:
        data = t.get("data") if isinstance(t, dict) else None
        if isinstance(data, dict) and isinstance(data.get("points"), list):
            kept = [
                p for p in data["points"]
                if not (isinstance(p, dict) and isinstance(p.get("values"), dict) and p["values"]
                        and all(_is_dropped(v, dropped) for v in p["values"].values()))
            ]  # fmt: skip
            data["points"] = kept or data["points"]
    for spec in (out.get("lists") or {}).values():
        # A list's row for an empty slot is never built, so its label and paths are not checked.
        if isinstance(spec, dict) and isinstance(spec.get("rows"), list):
            spec["rows"] = [
                r
                for r in spec["rows"]
                if not (isinstance(r, dict) and _is_dropped(r.get("value"), dropped))
            ]
    return out


def _validate_point_fill(where: str, fill: Any, catalogue: dict) -> list[str]:
    """A point's colour rule: {"when": [path, ">", path], "then": "F7922E", "else": "0A8FAD"}."""
    if not isinstance(fill, dict):
        return [f'{where} must be {{"when": [path, ">", path], "then": colour, "else": colour}}']
    errors = []
    when = fill.get("when")
    if not (isinstance(when, list) and len(when) == 3 and when[1] in FILL_OPS):
        errors.append(f"{where}.when must be [payload path, one of {list(FILL_OPS)}, payload path or number]")
    else:
        for k in (0, 2):
            if not (k == 2 and isinstance(when[k], (int, float)) and not isinstance(when[k], bool)):
                errors += _check_path(f"{where}.when[{k}]", when[k], catalogue, want="value")
    for key in ("then", "else"):
        c = fill.get(key)
        if not (isinstance(c, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", c)):
            errors.append(f'{where}.{key} must be a colour such as "F7922E"')
    return errors


def point_fill(fill: dict | None, payload: dict) -> str | None:
    """The colour a point's rule picks this period (a missing row counts as 0)."""
    if not fill:
        return None

    def num(x: Any) -> float:
        if isinstance(x, (int, float)) and not isinstance(x, bool):
            return float(x)
        v = resolve_path(payload, x)
        if isinstance(v, dict) and "value" in v:
            v = v["value"]
        n = _num(v) if v is not _MISSING else None
        return float(n) if isinstance(n, (int, float)) else 0.0

    a, op, b = fill["when"]
    return str(fill["then"] if FILL_OPS[op](num(a), num(b)) else fill["else"]).upper()


def _with_point_fill(dpts: list, idx: int, color: str, ser) -> list:
    """The series' point list with point ``idx`` filled ``color`` (its outline and the rest kept)."""
    from lxml import etree

    found = next((d for d in dpts if int(d.find(_c("idx")).get("val")) == idx), None)
    if found is None:
        found = etree.Element(_c("dPt"))
        etree.SubElement(found, _c("idx")).set("val", str(idx))
        etree.SubElement(found, _c("invertIfNegative")).set("val", "0")
        etree.SubElement(found, _c("bubble3D")).set("val", "0")
        base = ser.find(_c("spPr"))
        found.append(copy.deepcopy(base) if base is not None else etree.Element(_c("spPr")))
        dpts = [*dpts, found]
    sppr = found.find(_c("spPr"))
    if sppr is None:
        sppr = etree.SubElement(found, _c("spPr"))
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        for el in sppr.findall(_a(tag)):
            sppr.remove(el)
    solid = etree.Element(_a("solidFill"))
    etree.SubElement(solid, _a("srgbClr")).set("val", color)
    at = 1 if sppr.find(_a("xfrm")) is not None else 0
    at += 1 if sppr.find(_a("prstGeom")) is not None or sppr.find(_a("custGeom")) is not None else 0
    sppr.insert(at, solid)
    return dpts


def write_chart(shape, target: dict, plan: dict) -> list[str]:
    """Replace a chart's data in place. Returns notes for the run notes."""
    from pptx.chart.data import CategoryChartData

    notes: list[str] = []
    chart = shape.chart
    space = chart._chartSpace
    policy = target.get("policy") or {}
    rows_policy = policy.get("rows", "fit")
    colors = policy.get("colors", "position")
    axis = policy.get("axis", "auto")
    absent_value = None if policy.get("absent") == "blank" else 0
    sers = list(space.plotArea.sers)
    names = [_ser_name(s) for s in sers]
    old_cats, cat_fmt, _ = _cache_points(sers[0].find(_c("cat")))
    facts = chart_facts(chart)
    old_labels = facts["category_labels"]
    old_values = {}
    val_fmts = {}
    for s, n in zip(sers, names):
        vals, fmt, _ = _cache_points(s.find(_c("val")))
        old_values[n] = vals
        val_fmts[n] = fmt or "General"

    cats = list(plan["categories"])
    values = {k: list(v) for k, v in plan["values"].items()}
    date_cats = plan.get("date_categories") and facts["date_axis"]
    # A period-named series is found by its template and written under this run's name.
    renames: dict[str, str] = {}
    for written, template in (plan.get("series_templates") or {}).items():
        hit = next((n for n in names if n not in values and _same_series(template, n)), None)
        if hit is not None:
            renames[hit] = written
            values[hit] = values.pop(written)

    if rows_policy == "template_order":
        index = {_norm(c): i for i, c in enumerate(cats)}
        new_vals: dict[str, list[Any]] = {n: [] for n in values}
        unplaced = [c for c in cats if _norm(c) not in {_norm(x) for x in old_labels}]
        for label in old_labels:
            i = index.get(_norm(label))
            for n in values:
                new_vals[n].append(values[n][i] if i is not None else absent_value)
        absent = [label for label in old_labels if _norm(label) not in index]
        if absent:
            shown = "left blank" if absent_value is None else "shown as 0"
            notes.append(f"{target['id']}: no data this period for {absent}; {shown}")
        if unplaced:
            notes.append(f"{target['id']}: the data also has {unplaced}, which the chart has no place for (left out)")
        cats, values = list(old_labels), new_vals
        date_cats = False
    elif rows_policy == "roll":
        merged: dict[str, dict[str, Any]] = {}
        order: list[str] = []
        for i, label in enumerate(old_labels):
            key = str(label)
            order.append(key)
            merged[key] = {n: (old_values.get(n) or [])[i] if i < len(old_values.get(n) or []) else None for n in names}
        replaced = []
        for i, label in enumerate(cats):
            key = str(label)
            if key in merged:
                replaced.append(key)
            else:
                order.append(key)
                merged[key] = {n: None for n in names}
            for n, vals in values.items():
                merged[key][n] = vals[i]
        window = int(policy.get("window") or len(old_labels) or len(cats))
        order = order[-window:]
        if replaced:
            notes.append(f"{target['id']}: {replaced} were already in the chart and were updated, not added again")
        cats = order
        values = {n: [merged[k].get(n) for k in order] for n in names}
        date_cats = facts["date_axis"] and all(re.fullmatch(r"\d{4}-\d{2}-\d{2}", c) for c in cats)
    elif rows_policy == "fixed":
        n_old = len(old_labels)
        if len(cats) > n_old:
            notes.append(f"{target['id']}: {len(cats)} rows in the data, the chart keeps its {n_old}")
            cats = cats[:n_old]
            values = {k: v[:n_old] for k, v in values.items()}

    # Every series of the chart gets values: mapped ones from the payload; any other only when
    # the categories did not change (it keeps its own values).
    manual = {s["series"] for s in (target["data"].get("series") or []) if s.get("manual")}
    manual |= set(target["data"].get("manual") or [])  # a points chart's series typed in
    unmapped = [n for n in names if n not in values]
    if unmapped:
        same = [_norm(c) for c in cats] == [_norm(c) for c in old_labels]
        lost = [n for n in unmapped if n not in manual]
        if lost and not same:
            raise MapError(f"series {lost} are not in the map and the categories changed")
        for n in unmapped:
            values[n] = (
                [v if isinstance(v, float) else None for v in old_values[n]]
                if same
                else [None] * len(cats)
            )
        if lost:
            notes.append(f"{target['id']}: series {lost} kept their values (not in the map)")
        hand = [n for n in unmapped if n in manual]
        if hand:
            notes.append(
                f"{target['id']}: series {hand} are typed in by hand (not from Brandwatch); "
                + (
                    "they kept their values"
                    if same
                    else "they are empty now: type this period's figures in Edit Data"
                )
            )
    if plan.get("no_row"):
        shown = "left blank" if policy.get("absent") == "blank" else "shown as 0"
        notes.append(f"{target['id']}: no row this period for {plan['no_row']}; {shown}")

    labels_before = {n: list(old_labels) for n in names}
    dpts_before = {n: {i: copy.deepcopy(d) for i, d in _ser_dpts(s).items()} for s, n in zip(sers, names)}

    ext = space.find(_c("externalData"))
    if ext is not None:
        rid = ext.get(f"{{{R_NS}}}id")
        rel = chart.part.rels.get(rid) if rid else None
        if rel is not None and rel.is_external:
            space.remove(ext)
            chart.part.drop_rel(rid)
            notes.append(f"{target['id']}: the chart was linked to an outside workbook; it now holds its own data")

    cd = CategoryChartData(number_format=val_fmts[names[0]] if names else "General")
    if date_cats:
        cd.categories = [date.fromisoformat(c) for c in cats]
        if cat_fmt:
            cd.categories.number_format = cat_fmt
    else:
        cd.categories = [str(c) for c in cats] if cats else ["No data"]
    for n in names:
        vals = values[n] if cats else [0]
        cd.add_series(renames.get(n, n), vals, number_format=val_fmts[n])
    chart.replace_data(cd)

    # Data points and per-point labels past the new end go; colours follow the category on request.
    count = len(cats) or 1
    sers = list(space.plotArea.sers)
    for s, n in zip(sers, names):
        for dpt in s.findall(_c("dPt")):
            s.remove(dpt)
        captured = dpts_before.get(n) or {}
        new_dpts = []
        if colors == "identity":
            by_label = {_norm(labels_before[n][i]): d for i, d in captured.items() if i < len(labels_before[n])}
            for i, c in enumerate(cats):
                d = by_label.get(_norm(c))
                if d is not None:
                    d = copy.deepcopy(d)
                    d.find(_c("idx")).set("val", str(i))
                    new_dpts.append(d)
        else:
            new_dpts = [d for i, d in sorted(captured.items()) if i < count]
        for i, color in enumerate(plan.get("fills") or []):
            if color:
                new_dpts = _with_point_fill(new_dpts, i, color, s)
        for d in sorted(new_dpts, key=lambda d: int(d.find(_c("idx")).get("val"))):
            s.insert_element_before(
                d, "c:dLbls", "c:trendline", "c:errBars", "c:cat", "c:val", "c:smooth", "c:shape", "c:extLst"
            )
        dlbls = s.find(_c("dLbls"))
        if dlbls is not None:
            for lbl in dlbls.findall(_c("dLbl")):
                idx = lbl.find(_c("idx"))
                if idx is not None and int(idx.get("val")) >= count:
                    dlbls.remove(lbl)
    label_fmt = target["data"].get("labels")
    if label_fmt and facts["typed_labels"]:
        scale = target["data"].get("scale") or 1
        for s, n in zip(sers, names):
            for lbl in s.findall(f"{_c('dLbls')}/{_c('dLbl')}"):
                rich = lbl.find(f"{_c('tx')}/{_c('rich')}")
                if rich is None or rich.find(f".//{_a('fld')}") is not None:
                    continue
                i = int(lbl.find(_c("idx")).get("val"))
                v = values[n][i] if i < len(values[n]) else None
                text = format_value(
                    round(v / scale, 9) if isinstance(v, (int, float)) else None, label_fmt
                )
                ts = list(rich.iter(_a("t")))
                if ts:
                    ts[0].text = text
                    for t in ts[1:]:
                        t.text = ""
        notes.append(
            f"{target['id']}: {facts['typed_labels']} typed-in data label(s) rewritten as {label_fmt}"
        )
    elif facts["typed_labels"]:
        notes.append(
            f"{target['id']}: {facts['typed_labels']} data label(s) have typed-in text; they were left as they are "
            "and may still show last period's figures"
        )

    # Fixed axis limits that would cut off the new values.
    numbers = [v for vals in values.values() for v in vals if isinstance(v, (int, float))]
    if numbers and axis != "keep":
        hi, lo = max(numbers), min(numbers)
        for _, scaling in _axis_bounds(space):
            for tag, beyond in (("max", lambda b: hi > b), ("min", lambda b: lo < b)):
                el = scaling.find(_c(tag))
                if el is None:
                    continue
                try:
                    bound = float(el.get("val"))
                except (TypeError, ValueError):
                    continue
                if axis == "free" or beyond(bound):
                    scaling.remove(el)
                    if axis != "free":
                        notes.append(
                            f"{target['id']}: the axis {tag} ({bound:g}) would cut off the new values; "
                            "it is now automatic"
                        )
    return notes


# ---------------------------------------------------------------------------
# Writing: tables, figures, labels and narrative
# ---------------------------------------------------------------------------

_EMPHASIS = re.compile(r"(\*\*[^*]+\*\*)")


def set_paragraph_text(paragraph, text: str) -> None:
    """New text in a paragraph, in the formatting of its first run (other runs removed)."""
    runs = list(paragraph.runs)
    if not runs:
        run = paragraph.add_run()
        run.text = text
        return
    runs[0].text = text
    for extra in runs[1:]:
        extra._r.getparent().remove(extra._r)


def set_run_text(paragraph, run_no: int, text: str) -> None:
    paragraph.runs[run_no - 1].text = text


def set_cell_text(cell, text: str, fill: dict | None = None) -> None:
    """A cell's new text. A template with a line break fills the cell's paragraphs in turn (a
    figure on one line, its change on the next), each in its own formatting. Empty text empties
    every paragraph and keeps them, so next period's figures land in the same styles."""
    paras = list(cell.text_frame.paragraphs)
    if not text:
        for p in paras:
            set_paragraph_text(p, "")
        return
    lines = text.split("\n")
    templates = (
        fill["template"].split("\n")
        if fill and fill["template"].count("\n") == len(lines) - 1
        else None
    )
    for i, line in enumerate(lines):
        if i >= len(paras):
            new_p = copy.deepcopy(paras[-1]._p)
            paras[-1]._p.addnext(new_p)
            paras = list(cell.text_frame.paragraphs)
        if templates is not None:
            write_line(paras[i], templates[i], fill, line)
        elif not _same_words(paras[i], line):
            set_paragraph_text(paras[i], line)
    for extra in paras[len(lines) :]:
        extra._p.getparent().remove(extra._p)


def _pieces(template: str, fill: dict) -> list[tuple[str, str | None]]:
    """A template line as (new text, figure name or None) pieces: literal words, labels, figures."""
    out: list[tuple[str, str | None]] = []
    at = 0
    for m in _LABEL_REF.finditer(template):
        if m.start() > at:
            out.append((template[at : m.start()], None))
        name = m.group(1)
        if name in fill["shown"] and m.group(2) is None:
            out.append((fill["shown"][name], name))
        else:
            out.append(
                (fill["fixed"].get(m.group(0), m.group(0)), "")
            )  # a label: changes, like a figure
        at = m.end()
    if at < len(template):
        out.append((template[at:], None))
    return out


def _set_color(r, hex_colour: str) -> None:
    from lxml import etree

    rpr = r.find(_a("rPr"))
    if rpr is None:
        rpr = etree.SubElement(r, _a("rPr"))
        r.remove(rpr)
        r.insert(0, rpr)
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        for el in rpr.findall(_a(tag)):
            rpr.remove(el)
    fill = etree.Element(_a("solidFill"))
    etree.SubElement(fill, _a("srgbClr")).set("val", hex_colour)
    ln = rpr.find(_a("ln"))
    if ln is not None:
        ln.addnext(fill)
    else:
        rpr.insert(0, fill)


def _same_words(paragraph, text: str) -> bool:
    """True when a paragraph already reads ``text``, line breaks and spacing aside."""
    return " ".join(paragraph.text.split()) == " ".join(text.split())


def _loose(literal: str) -> str:
    """A template's fixed words as a pattern that takes the deck's own spacing between them."""
    parts = [part for part in re.split(r"(\s+)", literal) if part]
    return "".join(r"\s+" if part.isspace() else re.escape(part) for part in parts)


def write_line(paragraph, template: str, fill: dict, text: str) -> None:
    """One paragraph from a template, run by run: each piece takes the formatting of the run that
    held it last period (a change figure keeps its own colour, the words around it theirs), and a
    figure with sign colours takes the colour of its new sign. A paragraph that already reads the
    new text (spacing and line breaks aside) is left as it is, and the fixed words keep the deck's
    own spacing. When last period's text does not fit the template, the whole text goes in the
    paragraph's first run, as before."""
    if _same_words(paragraph, text):
        return
    runs = list(paragraph.runs)
    pieces = _pieces(template, fill)
    odd = any(el.tag in (_a("br"), _a("fld")) for el in paragraph._p)
    old = "".join(r.text for r in runs)
    pattern = "".join(
        f"(?P<p{i}>.*?)" if name is not None else f"(?P<p{i}>{_loose(t)})"
        for i, (t, name) in enumerate(pieces)
    )
    m = re.fullmatch(pattern, old, flags=re.S) if runs and not odd else None
    if m is None:
        set_paragraph_text(paragraph, text)
        if len(fill["colors"]) == 1 and len(fill["shown"]) == 1 and paragraph.runs:
            _set_color(paragraph.runs[0]._r, next(iter(fill["colors"].values())))
        return
    ends = []
    total = 0
    for r in runs:
        total += len(r.text)
        ends.append(total)

    def run_at(pos: int) -> int:
        return next((i for i, end in enumerate(ends) if pos < end), len(runs) - 1)

    # Chunks of new text, each with the run whose formatting it takes: a figure takes the run its
    # first character sat in; fixed words map character by character (they are the same words).
    chunks: list[list[Any]] = []  # [source run, text, figure name or None, colour]
    src = 0
    for i, (t, name) in enumerate(pieces):
        seg, start = m.group(f"p{i}"), m.start(f"p{i}")
        if name is None:
            t = seg  # the deck's own spacing between the same words
            for j, ch in enumerate(t):
                k = run_at(start + j)
                if chunks and chunks[-1][0] == k and chunks[-1][2] is None:
                    chunks[-1][1] += ch
                else:
                    chunks.append([k, ch, None, None])
            if t:
                src = chunks[-1][0]
            continue
        k = next((j for j, ch in enumerate(seg) if not ch.isspace()), None)
        if k is not None:
            src = run_at(start + k)
        chunks.append([src, t, name, fill["colors"].get(name) if name else None])
    # Words glued to a coloured figure in the same colour ("pp" after "-19") follow its new colour.
    for i, c in enumerate(chunks):
        if not c[3]:
            continue
        was = _run_color(runs[c[0]])
        for step in (1, -1):
            j = i + step
            while 0 <= j < len(chunks) and chunks[j][2] is None and was:
                if _run_color(runs[chunks[j][0]]) != was or not chunks[j][1].strip():
                    break
                chunks[j][3] = c[3]
                j += step
    merged: list[list[Any]] = []
    for c in chunks:
        if merged and merged[-1][0] == c[0] and merged[-1][3] == c[3] and not merged[-1][2] and not c[2]:
            merged[-1][1] += c[1]
        else:
            merged.append(list(c))
    anchor = runs[0]._r
    for src, t, _, colour in merged:
        r = copy.deepcopy(runs[src]._r)
        r.find(_a("t")).text = t
        if colour:
            _set_color(r, colour)
        anchor.addprevious(r)
    for old_run in runs:
        old_run._r.getparent().remove(old_run._r)


def _is_bold(run) -> bool:
    rpr = run._r.find(_a("rPr"))
    return rpr is not None and rpr.get("b") == "1"


def _lead_run(paragraph):
    """A box's heading: the paragraph's one run before a line break, with the text below it
    (a brand's name over its commentary). None when the paragraph has no such heading."""
    before = []
    for el in paragraph._p:
        if el.tag == _a("br"):
            after = [r for r in paragraph.runs if r._r.getparent() is paragraph._p]
            rest = after[len(before) :]
            return before[0] if len(before) == 1 and rest else None
        if el.tag == _a("r"):
            before.append(next(r for r in paragraph.runs if r._r is el))
    return None


def _reads_back_as(paragraph, text: str) -> str:
    """What a placed paragraph reads: under a heading run, the heading, a line break, the text."""
    lead = _lead_run(paragraph)
    if lead is None:
        return text.replace("**", "")
    m = re.match(r"\s*\*\*([^*]+)\*\*\s*", text)
    if m:
        return m.group(1).strip() + "\v" + text[m.end() :].replace("**", "")
    return lead.text + "\v" + text.replace("**", "")


def place_paragraph(paragraph, text: str) -> None:
    """A narrative paragraph, kept in its formatting: the paragraph's own runs give the styles.

    ``**words**`` become bold, in the style of a bold run the paragraph already has (or its
    main run made bold). Emphasis only adds: unmarked text never loses the template's style.

    A box whose heading run sits over its text (a name, a line break, the commentary) keeps the
    heading: the text goes below it. Text that opens with ``**words**`` renames the heading.
    """
    lead = _lead_run(paragraph)
    if lead is not None:
        m = re.match(r"\s*\*\*([^*]+)\*\*\s*", text)
        if m:
            lead.text = m.group(1).strip()
            text = text[m.end() :]
    runs = [r for r in paragraph.runs if lead is None or r._r is not lead._r]
    if lead is not None:
        br = next(el for el in paragraph._p if el.tag == _a("br"))
        runs = [r for r in runs if paragraph._p.index(r._r) > paragraph._p.index(br)]
    if not runs:
        paragraph.add_run().text = text.replace("**", "")
        return
    plain = max((r for r in runs if not _is_bold(r)), key=lambda r: len(r.text), default=runs[0])
    bold = next((r for r in runs if _is_bold(r)), None)
    pieces = [p for p in _EMPHASIS.split(text) if p]
    plain_r = copy.deepcopy(plain._r)
    bold_r = copy.deepcopy(bold._r) if bold is not None else None
    anchor = runs[0]._r
    parent = anchor.getparent()
    new_runs = []
    for piece in pieces:
        if piece.startswith("**") and piece.endswith("**") and len(piece) > 4:
            r = copy.deepcopy(bold_r if bold_r is not None else plain_r)
            rpr = r.find(_a("rPr"))
            if rpr is None:
                from lxml import etree

                rpr = etree.SubElement(r, _a("rPr"))
                r.remove(rpr)
                r.insert(0, rpr)
            rpr.set("b", "1")
            piece = piece[2:-2]
        else:
            r = copy.deepcopy(plain_r)
        t = r.find(_a("t"))
        t.text = piece
        new_runs.append(r)
    for r in new_runs:
        anchor.addprevious(r)
    for old in runs:
        parent.remove(old._r)


def write_narrative(shape, target: dict, paragraphs: list[str]) -> list[str]:
    """Place the model's paragraphs from ``from_paragraph`` on; each keeps its own formatting."""
    notes: list[str] = []
    tf = shape.text_frame
    start = int(target["data"].get("from_paragraph", 1)) - 1
    existing = list(tf.paragraphs)[start:]
    for i, text in enumerate(paragraphs):
        if i < len(existing):
            place_paragraph(existing[i], text)
        else:  # a paragraph more than last period: a copy of the last one, in its formatting
            last = list(tf.paragraphs)[-1]._p
            new = copy.deepcopy(last)
            last.addnext(new)
            from pptx.text.text import _Paragraph

            place_paragraph(_Paragraph(new, tf), text)
    extra = existing[len(paragraphs) :]
    for p in extra:
        p._p.getparent().remove(p._p)
    if extra:
        notes.append(f"{target['id']}: {len(extra)} paragraph(s) fewer than last period")
    return notes


def write_table(shape, target: dict, plan: dict) -> list[str]:
    notes: list[str] = []
    table = shape.table
    data = target["data"]
    header = int(data.get("header_rows", 1))
    policy = (target.get("policy") or {}).get("rows", "blank")
    if "cells" in plan:
        for c in plan["cells"]:
            if c["row"] > len(table.rows) or c["column"] > len(table.columns):
                raise MapError(f"the table has no row {c['row']}, column {c['column']}")
            set_cell_text(table.rows[c["row"] - 1].cells[c["column"] - 1], c["text"], c.get("fill"))
        if plan.get("no_row"):
            notes.append(
                f"{target['id']}: no data this period for {plan['no_row']}; those cells are empty"
            )
        return notes
    if policy == "template_order":
        # The table keeps its rows (a brand per row, logos beside them): each row takes the entry
        # whose name is in its key column.
        key_col = int(data.get("key_column", 1))
        fills = plan.get("fills") or [{} for _ in plan["rows"]]
        by_key = {_norm(k): (r, f) for k, r, f in zip(plan["keys"], plan["rows"], fills)}
        written: list[dict[int, str]] = []
        absent: list[str] = []
        placed: set[str] = set()
        for i in range(header, len(table.rows)):
            name = table.rows[i].cells[key_col - 1].text
            cells, row_fills = by_key.get(_norm(name), (None, {}))
            if cells is None:
                cells = {c["column"]: "" for c in data["columns"]}
                if name.strip():
                    absent.append(" ".join(name.split()))
            else:
                placed.add(_norm(name))
            for col, text in cells.items():
                set_cell_text(table.rows[i].cells[col - 1], text, row_fills.get(col))
            written.append(cells)
        plan["written_rows"] = written
        if absent:
            notes.append(f"{target['id']}: no data this period for {absent}; their cells are empty")
        extra = [k for k in plan["keys"] if _norm(k) not in placed]
        if extra:
            notes.append(
                f"{target['id']}: the data also has {extra}, which the table has no row for (left out)"
            )
        return notes
    rows = plan["rows"]
    room = len(table.rows) - header
    if len(rows) > room:
        if policy == "grow":
            tbl = table._tbl
            template_tr = tbl.tr_lst[-1]
            height = int(template_tr.get("h") or 0)
            for _ in range(len(rows) - room):
                tbl.append(copy.deepcopy(template_tr))
            shape.height = int(shape.height) + height * (len(rows) - room)
            notes.append(f"{target['id']}: {len(rows) - room} row(s) added to fit {len(rows)} entries")
        else:
            notes.append(
                f"{target['id']}: {len(rows)} entries, the table has room for {room}; the first {room} are shown"
            )
            rows = rows[:room]
    fills = plan.get("fills") or [{} for _ in plan["rows"]]
    for i in range(len(table.rows) - header):
        r = table.rows[header + i]
        cells = rows[i] if i < len(rows) else None
        for col in range(len(table.columns)):
            cell = r.cells[col]
            if cells is not None:
                if col + 1 in cells:
                    set_cell_text(cell, cells[col + 1], fills[i].get(col + 1))
            else:
                set_cell_text(cell, "")
    spare = max(0, (len(table.rows) - header) - len(rows))
    if spare:
        notes.append(f"{target['id']}: {spare} spare row(s) left blank")
    return notes


def write_spot(shape, target: dict, plan: dict) -> list[str]:
    """A figure or label: one paragraph, or one run of it when the map names a run."""
    data = target["data"]
    paragraph = shape.text_frame.paragraphs[int(data.get("paragraph", 1)) - 1]
    if data.get("run"):
        set_run_text(paragraph, int(data["run"]), plan["text"])
    elif plan.get("fill") and plan["text"]:
        write_line(paragraph, plan["fill"]["template"], plan["fill"], plan["text"])
    else:
        set_paragraph_text(paragraph, plan["text"])
    if "link" in plan:
        runs = list(paragraph.runs)
        if data.get("run"):
            runs = runs[int(data["run"]) - 1 : int(data["run"])]
        for r in runs:
            r.hyperlink.address = plan["link"]
    return [f"{target['id']}: left empty ({plan['blank']})"] if plan.get("blank") else []


# ---------------------------------------------------------------------------
# After writing: read every target back
# ---------------------------------------------------------------------------


def _close(a: Any, b: Any) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) <= 1e-9 * max(1.0, abs(float(a)), abs(float(b)))
    return (a is None and b in (None, "")) or (b is None and a in (None, "")) or str(a) == str(b)


def _workbook_values(chart) -> dict[str, list[Any]] | None:
    try:
        from openpyxl import load_workbook
    except ImportError:
        return None
    part = chart.part.chart_workbook.xlsx_part
    if part is None:
        return None
    wb = load_workbook(io.BytesIO(part.blob), read_only=True, data_only=True)
    ws = wb.worksheets[0]
    grid = [list(r) for r in ws.iter_rows(values_only=True)]
    if not grid:
        return {}
    out = {}
    for j, name in enumerate(grid[0][1:], start=1):
        if name is None:
            continue
        out[str(name)] = [row[j] if j < len(row) else None for row in grid[1:]]
    return out


def audit_target(prs, result: dict, target: dict, plan: dict) -> list[str]:
    slide = prs.slides[result["slide"] - 1]
    shape = _shape_by_id(slide, result["shape_id"])
    if shape is None:
        return ["the shape is not in the saved deck"]
    if plan.get("blanked"):
        data = target.get("data") or {}
        paragraphs = list(shape.text_frame.paragraphs)
        if target["kind"] == "narrative":
            got = " ".join(p.text for p in paragraphs[int(data.get("from_paragraph", 1)) - 1 :])
        else:
            p = paragraphs[int(data.get("paragraph", 1)) - 1]
            got = p.runs[int(data["run"]) - 1].text if data.get("run") else p.text
        return [f"was to be left empty but reads {got.strip()!r}"] if got.strip() else []
    problems: list[str] = []
    kind = target["kind"]
    if kind == "chart":
        sers = list(shape.chart._chartSpace.plotArea.sers)
        cats, _, _ = _cache_points(sers[0].find(_c("cat")))
        want_values = plan.get("written_values") or plan["values"]
        want_cats = plan.get("written_categories") or plan["categories"]
        if len(cats) != len(want_cats):
            problems.append(f"the chart has {len(cats)} categories, {len(want_cats)} were written")
        wb = _workbook_values(shape.chart)
        for s in sers:
            name = _ser_name(s)
            if name not in want_values:
                continue
            vals, _, _ = _cache_points(s.find(_c("val")))
            want = want_values[name]
            if len(vals) != len(want) or not all(_close(a, b) for a, b in zip(vals, want)):
                problems.append(f"series {name!r} does not read back as written")
            if wb is not None and name in wb:
                book = wb[name][: len(want)]
                if not all(_close(a, b) for a, b in zip(book, want)):
                    problems.append(
                        f"the chart's own workbook does not match series {name!r} (Edit Data would show old figures)"
                    )
    elif kind == "table" and "cells" in plan:
        table = shape.table
        for c in plan["cells"]:
            got = " ".join(table.rows[c["row"] - 1].cells[c["column"] - 1].text.split())
            if got != " ".join(c["text"].split()):
                problems.append(
                    f"row {c['row']}, column {c['column']} reads {got!r}, not {c['text']!r}"
                )
    elif kind == "table":
        table = shape.table
        header = int(target["data"].get("header_rows", 1))
        for i, cells in enumerate(
            (plan.get("written_rows") or plan["rows"])[: len(table.rows) - header]
        ):
            for col, text in cells.items():
                got = " ".join(table.rows[header + i].cells[col - 1].text.split())
                if got != " ".join(text.split()):
                    problems.append(f"row {header + i + 1}, column {col} reads {got!r}, not {text!r}")
    elif kind in ("text", "label"):
        data = target["data"]
        n = int(data.get("paragraph", 1))
        para = shape.text_frame.paragraphs[n - 1]
        got = para.runs[int(data["run"]) - 1].text if data.get("run") else para.text
        # Fixed words keep the deck's own spacing ("Oct 15  ·  reach 675K").
        if " ".join(got.split()) != " ".join(plan["text"].split()):
            problems.append(f"paragraph {n} reads {got!r}, not {plan['text']!r}")
        if plan.get("link"):
            linked = [r.hyperlink.address for r in para.runs if r.text.strip()]
            if not linked or any(a != plan["link"] for a in linked):
                problems.append(f"paragraph {n} does not link to {plan['link']}")
    elif kind == "narrative":
        start = int(target["data"].get("from_paragraph", 1)) - 1
        paras = list(shape.text_frame.paragraphs)[start:]
        got = [p.text for p in paras]
        want = [
            _reads_back_as(paras[i], text) if i < len(paras) else text.replace("**", "")
            for i, text in enumerate(plan["paragraphs"])
        ]
        if got != want:
            problems.append("the text does not read back as placed")
    return problems


# ---------------------------------------------------------------------------
# The number check: every figure in a sentence must be a payload value
# ---------------------------------------------------------------------------

_NUMBER = re.compile(
    r"(?<![\w.])([+\-−–]?)(\d{1,3}(?:[,   ]\d{3})+|\d+)([.,]\d+)?"
    r"(\s?(?:%|per ?cent|pts?\b|percentage points|points|bn\b|billion|[KkMmBb]\b|thousand|million|mn\b))?"
)
_QUOTE = re.compile(r"\"([^\"]{3,})\"|“([^”]{3,})”|«\s?([^»]{3,}?)\s?»|‘([^’]{3,})’")
_HANDLE = re.compile(r"(?<![\w@])@\w{2,}|\b[a-z0-9-]+(?:\.[a-z0-9-]+)*\.(?:com|net|org|fr|de|co\.uk|uk|io|es|it)\b")
_SCALE = {"k": 1e3, "thousand": 1e3, "m": 1e6, "mn": 1e6, "million": 1e6, "b": 1e9, "bn": 1e9, "billion": 1e9}


def _payload_numbers(payload: dict) -> list[float]:
    out: list[float] = []

    def walk(v: Any) -> None:
        if isinstance(v, bool) or v is None:
            return
        if isinstance(v, (int, float)):
            if math.isfinite(float(v)):
                out.append(float(v))
        elif isinstance(v, dict):
            for x in v.values():
                walk(x)
        elif isinstance(v, list):
            for x in v:
                walk(x)

    for key in ("kpis", "ranked_lists", "series", "lists"):
        walk(payload.get(key))
    return out


def _payload_strings(payload: dict) -> list[str]:
    out: list[str] = []

    def walk(v: Any) -> None:
        if isinstance(v, str):
            out.append(v)
        elif isinstance(v, dict):
            for x in v.values():
                walk(x)
        elif isinstance(v, list):
            for x in v:
                walk(x)

    for key in ("kpis", "ranked_lists", "series", "lists", "allowed_references"):
        walk(payload.get(key))
    return out


def _payload_dates(payload: dict, labels: dict) -> set[tuple[int, int]]:
    days: set[tuple[int, int]] = set()
    for s in _payload_strings(payload):
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            days.add((int(m.group(2)), int(m.group(3))))
    for v in labels.values():
        if isinstance(v, date):
            days.add((v.month, v.day))
    return days


def _years(payload: dict, labels: dict) -> set[int]:
    years = {v.year for v in labels.values() if isinstance(v, date)}
    for s in _payload_strings(payload):
        years |= {int(y) for y in re.findall(r"\b(19\d{2}|20\d{2})\b", s)}
    return years


def _readings(int_part: str, frac: str | None) -> list[tuple[float, int]]:
    """(value, decimals) a printed number can mean: 1,234 is 1234 (or 1.234 in French)."""
    digits = re.sub(r"[,   ]", "", int_part)
    out = []
    if frac:
        out.append((float(f"{digits}.{frac[1:]}"), len(frac) - 1))
    else:
        out.append((float(digits), 0))
    if not frac and re.fullmatch(r"\d{1,3},\d{1,2}", int_part):  # 8,6 % (a decimal comma)
        a, b = int_part.split(",")
        out.append((float(f"{a}.{b}"), len(b)))
    return out


def _matches(value: float, decimals: int, scale: float, numbers: list[float]) -> bool:
    for x in numbers:
        for v in (x, abs(x)):
            if scale > 1 and abs(v) < scale * (0.05 if decimals else 0.95):
                continue  # 0.8m reads 782,443; 1m never reads 40,000
            shown = float(_half_up(v / scale, decimals))
            if abs(shown - value) < 1e-9:
                return True
            # 3.8m from 3,849,000 shown as abbr: rounded to one decimal, the way the deck rounds it
            if scale > 1 and decimals == 0 and abs(float(_half_up(v / scale, 0)) - value) < 1e-9:
                return True
    return False


def sentences(text: str) -> list[str]:
    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z“\"«(•\-–0-9])", text.strip())
    return [p for p in parts if p.strip()]


def _part_of_a_name(text: str, m: re.Match, strings: list[str]) -> bool:
    """A number inside a name the payload holds (Peugeot 3008, 508 GT) is a name, not a figure."""
    if m.group(3) or m.group(4):
        return False
    number = m.group(2)
    before = re.search(r"([A-Za-z][\w\-]*)\s+$", text[: m.start(2)])
    after = re.match(r"\s*([A-Za-z][\w\-]*)", text[m.end() :])
    phrases = []
    if before:
        phrases.append(f"{before.group(1)} {number}")
    if after:
        phrases.append(f"{number} {after.group(1)}")
    for phrase in phrases:
        pattern = re.compile(rf"(?<!\w){re.escape(phrase.casefold())}(?!\w)")
        if any(pattern.search(s) for s in strings):
            return True
    return False


def check_sentence(sentence: str, payload: dict, numbers: list[float], labels: dict) -> list[str]:
    """What a sentence holds that the payload does not: figures, and quotes not in its text."""
    problems: list[str] = []
    strings = _payload_strings(payload)
    text = sentence
    for m in _QUOTE.finditer(sentence):
        quoted = next(g for g in m.groups() if g)
        if any(quoted.strip().casefold() in s.casefold() for s in strings):
            text = text.replace(m.group(0), " ")
        else:
            problems.append(f'the quote "{quoted[:60]}" is not text the payload holds')
    text = re.sub(r"\b(?:Q[1-4]|H[12]|FY\d{2,4}|W\d{1,2})\b", " ", text)
    years = _years(payload, labels)
    days = _payload_dates(payload, labels)
    month_words = "|".join(sorted((re.escape(k) for k in _ALL_MONTHS), key=len, reverse=True))
    for m in re.finditer(
        rf"(?i)\b(\d{{1,2}})(?:st|nd|rd|th|er)?\s+({month_words})\b|\b({month_words})\s+(\d{{1,2}})(?:st|nd|rd|th)?\b",
        text,
    ):
        day = int(m.group(1) or m.group(4))
        month = _ALL_MONTHS[(m.group(2) or m.group(3)).casefold()]
        if (month, day) not in days:
            problems.append(f'the date "{m.group(0).strip()}" is not a day in the payload')
        text = text[: m.start()] + " " * (m.end() - m.start()) + text[m.end() :]
    folded = [s.casefold() for s in strings]
    for m in _NUMBER.finditer(text):
        sign, int_part, frac, unit = m.group(1), m.group(2), m.group(3), (m.group(4) or "").strip().lower()
        token = m.group(0).strip()
        if _part_of_a_name(text, m, folded):
            continue
        if not frac and not unit and re.fullmatch(r"(19|20)\d{2}", int_part):
            if int(int_part) not in years:
                problems.append(f"the year {int_part} is not in the period or the payload")
            continue
        scale = 1.0
        for word, mult in _SCALE.items():
            if unit == word:
                scale = mult
        if not any(_matches(v, d, scale, numbers) for v, d in _readings(int_part, frac)):
            problems.append(f'the figure "{token}" is not a payload value')
        del sign
    return problems


def name_warnings(sentence: str, payload: dict) -> list[str]:
    refs = payload.get("allowed_references") or {}
    known = {str(v).casefold().lstrip("@") for vals in refs.values() if isinstance(vals, list) for v in vals}
    known |= {s.casefold().lstrip("@") for s in _payload_strings(payload)}
    out = []
    for m in _HANDLE.finditer(sentence):
        word = m.group(0).casefold().lstrip("@")
        if not any(word == k or word in k for k in known):
            out.append(f"{m.group(0)} is not in allowed_references")
    return out


def check_narrative(
    mp: dict, results: dict, narrative: dict, payload: dict, labels: dict, accepted: dict[str, str]
) -> tuple[list[dict], list[str]]:
    """(problems, warnings). Each problem has an id the user can accept."""
    problems: list[dict] = []
    warnings: list[str] = []
    numbers = _payload_numbers(payload)
    for t in mp["targets"]:
        if t["kind"] != "narrative" or results.get(t["id"], {}).get("state") not in SURE:
            continue
        paras = narrative.get(t["id"])
        if paras is None:
            problems.append({"id": t["id"], "text": "", "problems": ["no text was written for it"]})
            continue
        if not isinstance(paras, list) or not all(isinstance(p, str) for p in paras):
            problems.append({"id": t["id"], "text": "", "problems": ["its text must be a list of paragraphs"]})
            continue
        budget = t.get("budget") or {}
        if budget.get("paragraphs") and len(paras) > budget["paragraphs"]:
            problems.append(
                {
                    "id": f"{t['id']}.fit",
                    "text": "",
                    "problems": [f"{len(paras)} paragraphs; the shape holds {budget['paragraphs']}"],
                }
            )
        chars = sum(len(p.replace("**", "")) for p in paras)
        if budget.get("chars") and chars > budget["chars"] * 1.15:
            problems.append(
                {
                    "id": f"{t['id']}.fit",
                    "text": "",
                    "problems": [f"{chars} characters; about {budget['chars']} fit (it is not shrunk to fit)"],
                }
            )
        for i, p in enumerate(paras, start=1):
            for j, s in enumerate(sentences(p.replace("**", "")), start=1):
                sid = f"{t['id']}.{i}.{j}"
                probs = check_sentence(s, payload, numbers, labels)
                if probs:
                    problems.append({"id": sid, "text": s, "problems": probs})
                warnings += [f"{sid}: {w}" for w in name_warnings(s, payload)]
    open_problems = []
    for p in problems:
        key = accepted.get(p["id"])
        if key is not None and key == sha256_of(p["text"])[:12]:
            continue
        open_problems.append(p)
    return open_problems, warnings


# ---------------------------------------------------------------------------
# Run folder
# ---------------------------------------------------------------------------


def _paths(work: Path) -> dict[str, Path]:
    return {
        "request": work / "request.json",
        "state": work / "state.json",
        "inputs": work / "inputs",
        "parts": work / "parts",
        "tasks": work / "tasks",
        "output": work / "output",
        "map": work / "deck_map.json",
        "payload": work / "data-payload.json",
        "check": work / "check.json",
        "narrative": work / "narrative.json",
        "file": work / "inputs" / "report.recipe.json",
    }


def _load_run(work: Path) -> tuple[dict, dict]:
    P = _paths(work)
    if not P["request"].is_file():
        raise OptionError(f"no run in {work}. Run start first.")
    return _load_json(P["request"]), _load_json(P["state"])


def _write_task(work: Path, key: str, text: str) -> int:
    path = _paths(work)["tasks"] / f"{key}.md"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")
    return len(_split(text, PART_BYTES))


def _read_hint(work: Path, key: str) -> str:
    path = _paths(work)["tasks"] / f"{key}.md"
    n = len(_split(path.read_text(encoding="utf-8"), PART_BYTES)) if path.is_file() else 1
    if n == 1:
        return f'python "$H" show --work {work} {key}'
    return f'python "$H" show --work {work} {key} --part N   (N = 1 to {n}; read every part)'


def _labels(req: dict, rf: RecipeFile) -> dict[str, Any]:
    win = req["window"]
    start, end = date.fromisoformat(win["period_start"]), date.fromisoformat(win["period_end"])
    lang = rf.language
    out: dict[str, Any] = {
        "period_label": period_label(start, end, lang),
        "client": rf.client,
        "period_start": start,
        "period_end": end,
        "month": _month(end, lang),
        "year": str(end.year),
        "quarter": _quarter(start),
    }
    if win.get("prior_period_start"):
        ps, pe = (
            date.fromisoformat(win["prior_period_start"]),
            date.fromisoformat(win["prior_period_end"]),
        )
        out.update(
            prior_label=period_label(ps, pe, lang),
            prior_start=ps,
            prior_end=pe,
            prior_month=_month(pe, lang),
            prior_quarter=_quarter(ps),
        )
    out.update(rf.label_values())
    return out


# ---------------------------------------------------------------------------
# Locating files
# ---------------------------------------------------------------------------

_SEARCH_ROOTS = (
    Path.cwd(),
    Path("/app/uploads"),
    Path("/app/data"),
    Path("/mnt/data"),
    Path("/mnt/user-data"),
    Path("/mnt"),
    Path.home(),
    Path("/tmp"),
)
_SKIP_DIRS = {"/proc", "/sys", "/dev", "/usr", "/lib", "/lib64", "/bin", "/sbin", "/etc", "/boot", "/run", "/snap"}


def _walk(root: Path, max_depth: int):
    visited = 0
    for dirpath, dirnames, filenames in os.walk(root):
        visited += 1
        if visited > 20000:
            return
        rel = Path(dirpath).relative_to(root).parts
        if (
            dirpath in _SKIP_DIRS
            or len(rel) >= max_depth
            or any(p in rel for p in ("site-packages", "node_modules", "tasks", "inputs", ".git"))
        ):
            dirnames[:] = []
            continue
        for f in filenames:
            yield Path(dirpath) / f


def what_is(path: Path) -> str | None:
    """What an uploaded file looks like, judged by its content."""
    try:
        head = path.read_bytes()[:4]
    except OSError:
        return None
    if head == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(path) as zf:
                members = zf.namelist()
        except zipfile.BadZipFile:
            return None
        if "ppt/presentation.xml" in members:
            return "PowerPoint deck (.pptx)"
        return None
    if path.suffix.lower() in (".json", ".txt", ".md", "") and path.stat().st_size < 8_000_000:
        try:
            text = path.read_text("utf-8", errors="ignore")
        except OSError:
            return None
        if PAYLOAD_MARKER in text:
            return "saved bcr_run_recipe result (payload parts)"
        try:
            obj = json.loads(text)
        except json.JSONDecodeError:
            return None
        if isinstance(obj, dict):
            if FILE_MARKER in obj:
                rf = RecipeFile(obj, path)
                kind = "template" if rf.template else "recipe file"
                return f"report {kind}: {rf.name}" + (" (with a deck map)" if rf.deck_map else "")
            if obj.get("recipe_version") and "pulls" in obj:
                return "bare data recipe (pack it into a recipe file)"
    return None


def cmd_locate(args: argparse.Namespace) -> int:
    print(f"script: {Path(__file__).resolve()}  (report recipes {VERSION})")
    seen: set[Path] = set()
    hits = []
    for root in _SEARCH_ROOTS:
        if not root.is_dir():
            continue
        for path in _walk(root, 4):
            try:
                p = path.resolve()
            except OSError:
                continue
            if p in seen or str(p).startswith(str(HERE.parent)):
                continue
            seen.add(p)
            if p.suffix.lower() not in (".pptx", ".json", ".txt", ".md", ""):
                continue
            kind = what_is(p)
            if kind:
                hits.append((p, kind))
    if not hits:
        print("No recipe file, deck or payload found. Ask the user to attach them.")
        return 1
    for p, kind in sorted(hits, key=lambda h: str(h[0])):
        print(f"{kind}: {p}  ({p.stat().st_size / 1_048_576:.1f} MB)")
    return 0


# ---------------------------------------------------------------------------
# inspect / inventory / pack / fill
# ---------------------------------------------------------------------------


def cmd_inspect(args: argparse.Namespace) -> int:
    rf = load_file(args.file)
    brief = rf.brief
    print(f"report:   {rf.name}" + (f" for {rf.client}" if rf.client else ""))
    print(
        f"brief:    {brief.get('cadence', '?')}, compared with {brief.get('comparison') or 'nothing'}, "
        f"output {brief.get('output') or 'document'}, {len(rf.sections())} section(s)"
    )
    if rf.template:
        print(f"TEMPLATE: {len(rf.parameters)} parameter(s) to ask before a run:")
        for p in rf.parameters:
            print(
                f"  - {p.get('name')}: {p.get('ask')}"
                + (f" (e.g. {p.get('example')})" if p.get("example") else "")
                + (" [optional]" if p.get("optional") else "")
            )
    else:
        print(f"data:     Brandwatch project {rf.recipe.get('project_id')}, through {RECIPE_TOOL}")
    if rf.deck_map is None:
        print("map:      none (a deck report needs one: map, map-check, map-accept)")
    else:
        kinds: dict[str, int] = {}
        for t in rf.deck_map.get("targets", []):
            kinds[t.get("kind")] = kinds.get(t.get("kind"), 0) + 1
        print(f"map:      {sum(kinds.values())} targets ({', '.join(f'{v} {k}' for k, v in kinds.items())})")
    problems = rf.problems()
    if problems:
        print("PROBLEMS:")
        for p in problems:
            print(f"  - {p}")
    bundled = rf.bundled_deck()
    if bundled is not None and not args.deck:
        print(f"deck:     ships with its own deck, {bundled.name}: no deck needs attaching (start without --deck)")
    if args.deck:
        prs, size = open_deck(Path(args.deck))
        slides = inventory(prs)
        count = {k: sum(1 for s in slides for d in s["shapes"] if d["kind"] == k) for k in ("chart", "table", "picture")}
        print(
            f"deck:     {Path(args.deck).name}: {len(slides)} slides, {count['chart']} chart(s), "
            f"{count['table']} table(s), {count['picture']} picture(s) ({size:.1f} MB)"
        )
    return 2 if problems else 0


def cmd_inventory(args: argparse.Namespace) -> int:
    prs, _ = open_deck(Path(args.deck))
    _print_part(inventory_text(inventory(prs), cells=args.cells), args.part)
    return 0


def _json_arg(path: str | None, what: str) -> Any:
    if not path:
        return None
    p = Path(path)
    try:
        return _load_json(p)
    except (OSError, json.JSONDecodeError) as exc:
        raise OptionError(f"the {what} file {p.name} cannot be read: {exc}") from None


def cmd_pack(args: argparse.Namespace) -> int:
    base: dict[str, Any] = {}
    if args.base:
        base = copy.deepcopy(load_file(args.base).raw)
    raw: dict[str, Any] = {FILE_MARKER: FILE_VERSION}
    raw["name"] = args.name or base.get("name")
    for key, path in (("brief", args.brief), ("recipe", args.recipe), ("deck_map", args.map), ("built", args.built)):
        value = _json_arg(path, key)
        raw[key] = value if value is not None else base.get(key)
    if isinstance(raw["recipe"], dict) and "recipe" in raw["recipe"] and FILE_MARKER in raw["recipe"]:
        raise OptionError("--recipe is a whole recipe file; give its data recipe, or use --base")
    sha = args.sha or (base.get("recipe_sha256") if base.get("recipe") == raw["recipe"] else None)
    if sha:
        raw["recipe_sha256"] = sha.strip().lower()
    raw = {k: v for k, v in raw.items() if v is not None}
    if not raw.get("name"):
        raise OptionError("give the report a name (--name), e.g. 'Acme monthly media report'")
    rf = RecipeFile(raw)
    problems = rf.problems()
    if not rf.template and not sha:
        problems = [p for p in problems if not p.startswith("recipe_sha256")]
        problems.append(
            f"give --sha: the recipe_sha256 a validate call returned (this recipe hashes to {rf.recipe_sha256()})"
        )
    if problems:
        print("STATUS: NOT PACKED")
        for p in problems:
            print(f"  - {p}")
        return 2
    out = Path(args.out)
    if not out.name.endswith(".recipe.json"):
        out = out.with_name(out.stem.removesuffix(".recipe") + ".recipe.json")
    _save_json(out, raw)
    print("STATUS: PACKED")
    print(f"file:     {out}")
    print(f"report:   {rf.name}; {len(rf.sections())} section(s)" + ("; a TEMPLATE" if rf.template else ""))
    if rf.deck_map:
        print(f"map:      {len(rf.deck_map.get('targets', []))} targets")
    print("Give the user this file to download, with how to run it next period.")
    return 0


def cmd_fill(args: argparse.Namespace) -> int:
    rf = load_file(args.file)
    answers = _json_arg(args.answers, "answers")
    if not isinstance(answers, dict):
        raise OptionError("the answers file must be a JSON object: {parameter name: answer}")
    filled, notes = fill_template(rf, answers)
    out = RecipeFile(filled)
    problems = [p for p in out.problems() if not p.startswith("deck_map")]
    if problems:
        print("STATUS: NOT FILLED")
        for p in problems:
            print(f"  - {p}")
        return 2
    dest = Path(args.out)
    _save_json(dest, filled)
    print("STATUS: FILLED")
    print(f"file:     {dest}  (recipe_sha256 {filled['recipe_sha256']})")
    for n in notes:
        print(f"NOTE: {n}")
    print("The user may keep this file for this project: next time they are asked only for the dates.")
    return 0


# ---------------------------------------------------------------------------
# map / map-check / map-accept
# ---------------------------------------------------------------------------

MAP_TASK = """\
# Task: draw the deck map

You are mapping the user's report deck for its report recipe. Each period the script
rewrites chart data, table rows, single figures (KPI tiles) and labels (the period
on a title slide) from the report's payload, and places the narrative you write for
each section of the brief. Nothing is drawn or moved: the deck's own formatting
stays.

Read every part of this task, then write ONE JSON object with Python `json.dump` to

    {map_path}

and run:  python "$H" map-check --work {work} --file {map_path}

## The map

```json
{{
  "map_version": 1,
  "targets": [
    {{"id": "daily-mentions", "what": "Daily mentions", "kind": "chart",
      "slide": {{"number": 4, "title": "Peak Days"}}, "shape": {{"name": "Chart 5", "id": 6}},
      "data": {{"rows": "series.daily_volume", "category": "date",
               "series": [{{"series": "Mentions", "value": "volume"}}]}},
      "policy": {{"rows": "fit"}}}},
    {{"id": "tone", "what": "Tonality split", "kind": "chart",
      "slide": {{"number": 3, "title": "Tonality"}}, "shape": {{"name": "Diagramm 18", "id": 5}},
      "data": {{"rows": "ranked_lists.sentiment_split", "category": "name",
               "series": [{{"series": "Share", "value": "share_pct"}}]}},
      "policy": {{"rows": "template_order"}}}},
    {{"id": "mentions-vs-prior", "what": "Mentions this month and last", "kind": "chart",
      "slide": {{"number": 2, "title": "Executive Summary"}}, "shape": {{"name": "Chart 3", "id": 3}},
      "data": {{"points": [{{"category": "{{prior_label}}", "values": {{"Mentions": "kpis.prior_mentions"}}}},
                          {{"category": "{{period_label}}", "values": {{"Mentions": "kpis.total_mentions"}}}}]}}}},
    {{"id": "top-stories", "what": "Top stories by reach", "kind": "table",
      "slide": {{"number": 5, "title": "Top Stories"}}, "shape": {{"name": "Table 2", "id": 2}},
      "data": {{"rows": "ranked_lists.stories_by_reach", "header_rows": 1, "limit": 5,
               "columns": [{{"column": 1, "value": "title"}}, {{"column": 2, "value": "publication"}},
                           {{"column": 3, "value": "value", "format": "abbr"}}]}},
      "policy": {{"rows": "blank"}}}},
    {{"id": "total-reach", "what": "Reach tile", "kind": "text",
      "slide": {{"number": 2, "title": "Executive Summary"}}, "shape": {{"name": "TextBox 16", "id": 11}},
      "data": {{"value": "kpis.total_reach", "format": "abbr_lower", "paragraph": 1}}}},
    {{"id": "sov-pair", "what": "Share of voice, corporate and product", "kind": "text",
      "slide": {{"number": 2, "title": "Executive Summary"}}, "shape": {{"name": "TextBox 9", "id": 9}},
      "data": {{"values": {{"corp": {{"value": "kpis.corporate_sov_pct", "format": "pct1"}},
                          "prod": {{"value": "kpis.product_sov_pct", "format": "pct1"}}}},
               "template": "{{corp}} | {{prod}}"}}}},
    {{"id": "cover-period", "what": "Period on the cover", "kind": "label",
      "slide": {{"number": 1, "title": null}}, "shape": {{"name": "Subtitle 4", "id": 5}},
      "data": {{"template": "Omnichannel Analysis – {{period_label}}", "paragraph": 1}}}},
    {{"id": "exec-text", "what": "Executive summary text", "kind": "narrative",
      "slide": {{"number": 2, "title": "Executive Summary"}}, "shape": {{"name": "Text Placeholder 12", "id": 13}},
      "data": {{"section": "exec-summary"}}}},
    {{"id": "sov-by-month", "what": "Share of voice by month", "kind": "needs_data",
      "slide": {{"number": 6, "title": "Competitors"}}, "shape": {{"name": "Chart 9", "id": 9}},
      "note": "monthly volume for each competitor; the recipe has no competitor pull"}}
  ]
}}
```

Rules:

- One target per chart, table, KPI tile and label that changes each period, and one
  narrative target per text box that holds a section's writing. Copy `slide.number`,
  `slide.title`, `shape.name` and `shape.id` from the inventory below, exactly. Use
  `"title": null` when the slide's title changes each period (it holds a date or the
  period). When several shapes on a slide share a name, the id tells them apart.
- `data.rows` is a list in the payload (`ranked_lists.<name>` or `series.<name>`);
  `category` and each series `value` are fields of its rows (the catalogue below lists
  them; `by_sentiment.positive` reaches into a breakdown). `series` names are the
  chart's series names exactly as the inventory shows them. Map every series. The
  inventory prints each series' values: check them, because a series NAME can be
  wrong (a header cell broken to "#REF!", a label typed over the legend). Map by what
  the values are, and say in `what` when a name does not match its values.
- A chart of single figures (this period against the last) uses `points`: each point
  is a category with one payload path per series. `{{period_label}}` and
  `{{prior_label}}` become the run's period names. A bar whose colour means
  something (orange where negative outweighs positive) takes a rule:
  `"fill": {{"when": ["<path>", ">", "<path or number>"], "then": "F7922E",
  "else": "0A8FAD"}}`, with the deck's own two colours. `"dropped": "blank"` keeps
  a left-out template slot's place, unnamed and empty, so bars stay beside their
  rows; the default drops the point.
- `policy.rows` for a chart: `fit` (the chart takes the rows the data has: top lists,
  daily trends), `fixed` (keep the chart's number of categories), `template_order`
  (keep the chart's own categories and order, e.g. Positive / Neutral / Negative, a
  set of brands with logos beside them, or the months of a year to date; the data
  fills them by name), `roll` (a trend that keeps its history: this period's points
  are added at the end and the oldest drop off). With `template_order`,
  `policy.absent` says what a category with no data shows: `zero` (the default) or
  `blank` (months of a year not reached yet). For a table: `blank` (spare rows are
  emptied; extra entries are left out) or `grow` (rows are added).
- `policy.colors`: `identity` when bars are coloured by what they are (a brand colour
  that must follow the brand when the ranking changes); otherwise leave it out.
- `limit` keeps the first n rows (a top 5 table).
- Formats: `int` (1,234), `dec1`, `pct0` (16%; a share above 0 that rounds to 0 is <1%)
  and `pct1` (16.4%) for values already in percent, `signed_pct0` (+19%), `signed_int`
  (+3, for points: `"{{c}}pp"`), `abbr` (2.1M), `abbr_lower` (3.8m, 9.9bn, 782k),
  `millions1` (a tile that always reads in millions: 0.8m, 3.8m), `text`,
  `date:%-d %b` (14 Oct), `week` (a week's first day as Nov 2–8). A month's rows have dates like 2026-08: `"category_format":
  "date:%b"` names them Aug, to match a chart's own month names.
  A figure tile's `template` adds fixed words: `"{{value}} mentions"`. Several figures
  in one paragraph use `values` (as `sov-pair` above). When a tile's figure and its
  words are separate runs (the inventory shows a paragraph's run count), add
  `"run": n` to write that run only and keep the others.
- One row of a list fills a card (a story's outlet, date and reach; the top
  account): `ranked_lists.stories_by_reach.0.publication` is the first row's field
  (0 is the first row). Add `"absent": "blank"` so a card whose row is not there
  this period is emptied rather than left with last period's text.
- Words that carry a link (the inventory marks the paragraph `(link)`: "Read the story")
  take `"link"`, the row's address, so they open this period's story:
  `{{"template": "Read the story", "link": "ranked_lists.stories_by_reach.0.url"}}`
  (no value: the words stay as they are). A figure or headline can take a link too.
- A row can also be named: `ranked_lists.sov[Genius Sports].value` is the row whose name
  (or date) is Genius Sports. Use it when a figure belongs to a fixed brand, region or
  channel (a logo beside it, a column per region) rather than to a rank. A named row
  that is not there this period shows as empty (a text with `"absent": "blank"`, a
  table cell) or as 0 in a chart (blank with `policy.absent: "blank"`).
  `ranked_lists.hashtags_by_volume[highest negative_pct].name` is the row ranked first
  on another field (`[highest negative_pct 2]` the second): the most negative hashtag in
  a list ranked by posts.
- A chart whose series are fixed things (a 100% bar with one series per channel, a
  ring per media type) uses `points` with named rows:
  `{{"category": "Social Media", "values": {{"X": "ranked_lists.channels[X].share_pct", "Reddit": "ranked_lists.channels[Reddit].share_pct"}}}}`.
- A series whose figures come from another list (a stacked chart of traditional and
  social reach by day, each its own series in the payload) names it:
  `{{"series": "Social Reach", "rows": "series.social_daily", "value": "reachEstimate"}}`.
  Its rows line up with `data.rows` by `category`; a category it lacks stays empty.
- `"scale": 0.01` (in `data`) when a chart holds percentages as fractions: its values
  read 0.24 for 24% (the inventory prints them).
- Data labels typed by hand (the inventory prints their text) keep last period's
  figures unless `data.labels` names a format: each label is rewritten with its point's
  new figure, before the scale (`pct0` for '24%', `abbr_lower` for '183k'). Look at the
  typed text to choose the format.
- A series that is not from Brandwatch (a share price typed in) is
  `{{"series": "Share Price", "manual": true}}`: it keeps its values while the categories
  stay, and is emptied, with a note to type it in, when they change. A chart mapped with
  `points` lists such series in `data.manual`: `"manual": ["Other Topics"]`.
- Highlighted points in a series of their own (the busiest days in another colour, stacked
  on the daily bars; the most negative hashtags): both series read the same field, and
  `"pick"` splits the rows between them:
  `{{"series": "Peak days", "value": "volume", "pick": {{"top": 4}}}}` and
  `{{"series": "Mentions per day", "value": "volume", "pick": {{"except_top": 4}}}}`; the
  other rows show 0. `"by"` ranks on another field: `"pick": {{"top": 2, "by": "negative_pct"}}`.
  Count the highlighted points in the inventory's values.
- A flat line at one figure (a baseline daily average) is
  `{{"series": "Baseline", "constant": "kpis.baseline_daily_avg"}}`. A series whose name
  carries the period (`Oct 1–14 daily average`) is named with labels,
  `"{{prior_start:%b %-d}}–{{prior_end:%-d}} daily average"`, and is renamed each run.
- A horizontal bar chart that lists its top entry last (the inventory's categories start
  with the smallest) takes `"reverse": true`.
- Bars in one series coloured by rank on another field (the two most negative topics in
  orange) take `"fill": {{"top": 2, "by": "negative_pct", "then": "F7922E", "else":
  "0A8FAD"}}` in `data`; at most half the bars are highlighted, and only where the field is
  above 0. `"pad": 6` keeps six places (bars beside a table's six rows): spare ones are empty.
- Single figures that should be ranked (a topic per slot, each with its own KPI) become a
  list the deck can sort: the map's `lists` (beside `targets`) builds it, as
  `{{"topics_by_share": {{"rows": [{{"name": "{{topic_1_label}}", "value": "kpis.topic_1_share_pct",
  "volume": "kpis.topic_1_volume"}}, ...], "sort": "value"}}}}`. Targets read it as
  `lists.topics_by_share` (rows highest first, each with `rank`), or one row as
  `lists.topics_by_share.0.name`. A row whose value was left out is not a row.
- `"format": "names"` writes a list's row names in one line ("Online News, X, Reddit");
  `"names:5"` keeps the first five and counts the rest ("+ 3 more").
- A table column can hold several figures, as a tile does:
  `{{"column": 2, "values": {{"v": {{"value": "value", "format": "int"}}, "c": {{"value": "change_pct", "format": "signed_pct0"}}}}, "template": "{{v}} ({{c}} QoQ)"}}`.
  A table whose rows are fixed brands (logos beside them) takes
  `policy.rows: "template_order"`: each row is filled from the entry whose `name` (or
  `data.key`) matches the text in its `key_column` (default 1), which is never written.
- Signed figures typed in colour (the inventory says "signed figures are coloured: +
  00B050, - FF0000, 0 FFC000") keep that rule: give the figure `"colors": {{"up":
  "00B050", "down": "FF0000", "zero": "FFC000"}}` (zero only when the deck colours
  an unchanged figure) and its colour follows its new sign. A template's other words
  keep the formatting they have in the deck, run by run.
- A cell that holds a figure over its change (the inventory shows the cell's lines
  with `\\n`) takes the line break in its template: `"{{v}}\\n({{c}} QoQ)"`.
- A table of single figures, or one turned on its side (a row per metric, a column per
  region), uses `cells` instead of `rows` and `columns`:
  `{{"cells": [{{"row": 2, "column": 2, "value": "ranked_lists.regions[EMEA].value", "format": "int"}}]}}`
  (rows and columns count from 1, header rows included); a cell takes `values` and
  `template` too.
- Text the deck types in capitals (`MENTIONS, OCT 15 – NOV 8`) takes `"case": "upper"`.
- `label` targets hold words that change with the period: the cover's month, a "vs
  September" caption, "Quarterly Report {{quarter}}" (Q3). Labels: {labels}. Dates take a
  pattern: `{{period_end:%-d %B %Y}}`.
- `narrative` targets: `data.section` is the brief section the text answers (below).
  Narrative never goes on a shape that holds a figure. When a box keeps a fixed
  heading in its first paragraph, `"from_paragraph": 2` leaves it alone. A callout
  that sits over one day of a chart can be rewritten, but it cannot move: write its
  text for the day it points at, or leave it out of the map.
- A chart or table whose data the payload does not hold, or which is not from
  Brandwatch, is a `needs_data` target with a `note` saying exactly what is missing.
  Do not map it to something close.
- Leave out titles that never change, dividers, logos and pictures: pictures are never
  refreshed (the run notes name them).

## The brief's sections

{sections}

## The payload catalogue (from the recipe; every field the payload will have)

{catalogue}

## The deck

{inventory}
Complete.
"""


def catalogue_text(cat: dict[str, dict[str, Any]]) -> str:
    lines = []
    for path, entry in cat.items():
        if path.startswith("period."):
            continue
        if entry["kind"] == "list":
            lines.append(f"- `{path}`: rows with {', '.join(entry['fields'])}")
        elif entry["kind"] != "object":
            lines.append(f"- `{path}`")
    return "\n".join(lines)


def sections_text(rf: RecipeFile) -> str:
    lines = []
    for sid, s in rf.sections().items():
        lines.append(f"- `{sid}`: {s.get('title')}: {s.get('answers')} (fields: {', '.join(s.get('fields') or [])})")
    return "\n".join(lines) or "(the brief has no sections)"


def cmd_map(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    rf = load_file(args.file)
    if rf.template:
        raise OptionError("map a template from a filled copy (fill), so the recipe's outputs are known")
    deck = Path(args.deck) if args.deck else rf.bundled_deck()
    if deck is None:
        raise OptionError("pass --deck: the deck to map")
    args.deck = str(deck)
    prs, _ = open_deck(deck)
    P = _paths(work)
    work.mkdir(parents=True, exist_ok=True)
    slides = inventory(prs)
    _save_json(work / "inventory.json", slides)
    text = MAP_TASK.format(
        map_path=P["map"],
        work=work,
        labels=", ".join(f"{{{k}}}" for k in sorted(rf.label_keys())),
        sections=sections_text(rf),
        catalogue=catalogue_text(payload_catalogue(rf.recipe)),
        inventory=inventory_text(slides),
    )
    n = _write_task(work, "map", text)
    _save_json(
        work / "map-request.json", {"file": str(Path(args.file).resolve()), "deck": str(Path(args.deck).resolve())}
    )
    print("STATUS: MAP TASK")
    print(f"task:     map  ({n} part(s))")
    print(f"read it:  {_read_hint(work, 'map')}")
    print(f"write:    {P['map']}")
    print(f'check:    python "$H" map-check --work {work} --file {P["map"]}')
    return 0


def _budget(shape: dict, from_paragraph: int) -> dict[str, int]:
    """How much text a narrative box holds: its paragraphs, and roughly the characters that fit."""
    paras = (shape.get("paragraphs") or [])[from_paragraph - 1 :]
    used = sum(len(p) for p in paras)
    pt = shape.get("font_pt") or 14.0
    width_pt, height_pt = shape["width"] / 12_700, shape["height"] / 12_700
    per_line = max(1, int(width_pt / (pt * 0.5)))
    lines = max(1, int(height_pt / (pt * 1.25)))
    capacity = int(per_line * lines * 0.85)
    return {"paragraphs": max(1, len(paras)), "chars": max(used, capacity), "template_chars": used}


def enrich_map(mp: dict, slides: list[dict]) -> dict:
    """Fill each target's fingerprint (expect, position, budget) from the deck it was drawn on."""
    out = copy.deepcopy(mp)
    for t in out.get("targets", []):
        res = match_target(slides, {**t, "expect": t.get("expect") or {}})
        if res["state"] not in SURE:
            continue
        shape = next(s for s in slides[res["slide"] - 1]["shapes"] if s["id"] == res["shape_id"])
        t["shape"]["id"] = shape["id"]
        t["shape"]["position"] = {"left": shape["left"], "top": shape["top"]}
        if t["kind"] == "chart":
            t["expect"] = {"chart_type": shape["chart_type"], "series": shape["series"]}
        elif t["kind"] == "table":
            data = t.get("data") or {}
            # A table of cells is written cell by cell: its first row may be a figure, not a header.
            header = 0 if "cells" in data else int(data.get("header_rows", 1))
            t["expect"] = {"cols": shape["cols"], **({"header": shape["cells"][0]} if header and shape["cells"] else {})}
        elif t["kind"] == "narrative" and "budget" not in t:
            t["budget"] = _budget(shape, int(t["data"].get("from_paragraph", 1)))
    return out


def map_table(mp: dict, results: list[dict]) -> str:
    by_id = {r["id"]: r for r in results}
    lines = ["| # | Slide | Shape | Shows | From | Rows |", "|---|---|---|---|---|---|"]
    for i, t in enumerate(mp["targets"], start=1):
        r = by_id.get(t["id"], {})
        slide = f"{t['slide']['number']}" + (f" {t['slide'].get('title')}" if t["slide"].get("title") else "")
        data = t.get("data") or {}
        if t["kind"] == "needs_data":
            src = f"NOT IN THE PAYLOAD: {t.get('note', '')}"
        elif t["kind"] == "chart" and "points" in data:
            src = "; ".join(
                f"{p['category']}: " + ", ".join(f"{k}={v}" for k, v in p["values"].items()) for p in data["points"]
            )
        elif t["kind"] == "chart":
            src = (
                f"{data.get('rows')} ({data.get('category')} → "
                + ", ".join(
                    f"{s['series']}="
                    + (
                        "TYPED BY HAND"
                        if s.get("manual")
                        else f"{s['constant']} on every point"
                        if s.get("constant") is not None
                        else str(s.get("value"))
                        + (f" {_pick_text(s['pick'])}" if isinstance(s.get("pick"), dict) else "")
                    )
                    for s in data.get("series", [])
                )
                + ")"
            )
        elif t["kind"] == "table" and "cells" in data:
            src = "; ".join(f"r{c['row']}c{c['column']}={_spec_text(c)}" for c in data["cells"])
        elif t["kind"] == "table":
            src = (
                f"{data.get('rows')} ("
                + ", ".join(f"col {c['column']}={_spec_text(c)}" for c in data["columns"])
                + ")"
            )
        elif t["kind"] == "text":
            src = ", ".join(str(v.get("value")) for v in text_values(data).values())
            if data.get("template", "{value}") != "{value}":
                src += f' as "{data["template"]}"'
            if data.get("link") is not None:
                src = f"{src}, linked to {data['link']}".lstrip(", ").strip()
        elif t["kind"] == "label":
            src = f'"{data.get("template")}"'
        else:
            b = t.get("budget") or {}
            src = f"section {data.get('section')} (you write it; about {b.get('chars', '?')} characters)"
        rows = (t.get("policy") or {}).get("rows", "") + (f", top {data['limit']}" if data.get("limit") else "")
        state = "" if r.get("state") in SURE or not r else f" ({r.get('state', '?').upper()})"
        lines.append(f'| {i} | {slide} | {t["kind"]} "{t["shape"]["name"]}"{state} | {t["what"]} | {src} | {rows} |')
    return "\n".join(lines)


def _spec_text(spec: dict) -> str:
    """A figure spec in a few words for the map table: the path, or the template with its paths."""
    vals = text_values(spec)
    if not isinstance(spec.get("values"), dict) and spec.get("template", "{value}") == "{value}":
        return str(vals["value"].get("value"))
    return (
        f'"{spec.get("template", "{value}")}" ('
        + ", ".join(f"{k}={v.get('value')}" for k, v in vals.items())
        + ")"
    )


def cmd_map_check(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    req_path = work / "map-request.json"
    if not req_path.is_file():
        print(f'ERROR: no map task in {work}. Run:  python "$H" map --work {work} --file … --deck …')
        return 2
    mreq = _load_json(req_path)
    rf = load_file(mreq["file"])
    try:
        mp = _load_json(Path(args.file))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"ERROR: the map cannot be read: {exc}")
        return 2
    lists = mp.get("lists") if isinstance(mp, dict) else None
    errors, _ = validate_map(
        mp, payload_catalogue(rf.recipe, lists), sections=set(rf.sections()), labels=rf.label_keys()
    )
    if errors:
        print("STATUS: MAP NOT VALID")
        for e in errors:
            print(f"  - {e}")
        print("Fix the map file and run map-check again.")
        return 2
    slides = _load_json(work / "inventory.json")
    results = deck_check(slides, mp)
    bad = [r for r in results if r["state"] not in SURE and r["state"] != STATE_NEEDS_DATA]
    if bad:
        print("STATUS: MAP DOES NOT FIT THE DECK")
        for r in bad:
            print(f"  - {r['id']}: {r['message']}")
        print("Copy slide numbers, titles and shape names from the inventory exactly, then run map-check again.")
        return 2
    mp = enrich_map(mp, slides)
    deck = Path(mreq["deck"])
    mp["drawn_on"] = {"deck": deck.name, "sha256": file_sha256(deck), "slides": len(slides), "date": date.today().isoformat()}
    _save_json(work / "deck_map.checked.json", mp)
    print("STATUS: MAP OK")
    print("Show the user this table and ask them to confirm it (or say what to change):")
    print()
    print(map_table(mp, results))
    print()
    mapped = {t["shape"].get("id") for t in mp["targets"]}
    unmapped = [
        f"slide {s['number']} {d['kind']} \"{d['name']}\""
        for s in slides
        for d in s["shapes"]
        if d["kind"] in ("chart", "table") and d["id"] not in mapped
    ]
    if unmapped:
        print(f"NOT IN THE MAP (left as they are every run): {'; '.join(unmapped)}")
    pics = pictures_by_slide(slides)
    if pics:
        print(f"PICTURES (never refreshed): {sum(len(v) for v in pics.values())} on slide(s) {', '.join(map(str, pics))}")
    print(f'When the user confirms:  python "$H" map-accept --work {work}')
    return 0


def cmd_map_accept(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    checked = work / "deck_map.checked.json"
    if not checked.is_file():
        print("ERROR: no checked map. Run map-check first, and show the user its table.")
        return 2
    mreq = _load_json(work / "map-request.json")
    rf = load_file(mreq["file"])
    raw = copy.deepcopy(rf.raw)
    raw["deck_map"] = _load_json(checked)
    if isinstance(raw.get("brief"), dict):
        raw["brief"]["output"] = "deck"
    dest = _paths(work)["output"] / f"{rf.stem}.recipe.json"
    _save_json(dest, raw)
    print("STATUS: MAP SAVED")
    print(f"file:     {dest}  (the recipe file with the deck map; the user keeps this one from now on)")
    print(
        f'next:     python "$H" start --work rr_run --file "{dest}" --deck "{mreq["deck"]}" '
        "--period-start YYYY-MM-DD --period-end YYYY-MM-DD"
    )
    return 0


# ---------------------------------------------------------------------------
# start / resolve: the deck check, before any data is pulled
# ---------------------------------------------------------------------------

RECIPE_CALL_TASK = """\
# Task: pull the report's data

Call the tool `{tool}` once, with exactly this JSON object as its arguments: nothing
added, removed or reworded.

```json
{call}
```

The result holds the payload in parts (each has the key `{marker}`). Save each entry of
the result's `parts` to `{work}/parts/part-<n>.json`, exactly as returned, from Python with
a raw triple-quoted string so no character changes. If the result holds fewer parts than
`payload.parts` says, fetch each missing one with
`{{"mode": "part", "run_ref": "<run_ref from the result>", "part": <n>}}` and save it the same way.
If the status is `empty_period`, stop: Brandwatch holds nothing for these dates.

Then run:  python "$H" ingest --work {work}
Complete.
"""


def paused_text(results: list[dict], work: Path) -> list[str]:
    lines = ["STATUS: PAUSED", "The deck does not match the map everywhere. Nothing has been written.", ""]
    lines += check_lines(results)
    renamed = [r for r in results if r["state"] == STATE_RENAMED]
    lines += [
        "",
        "Ask the user which they want (show them the lines above, in plain words):",
        f'  1. Continue on what is sure:      python "$H" resolve --work {work} --sure-only',
        "  2. Fix the deck and attach it again, then:",
        f'                                    python "$H" resolve --work {work} --deck "<new deck>"',
        "  3. Update the deck map with them (what a shape shows, a series name, a slide), then:",
        f'                                    python "$H" resolve --work {work} --map "<edited copy of {work}/deck_map.json>"',  # noqa: E501
    ]
    if renamed:
        ids = " ".join(f"--accept {r['id']}" for r in renamed)
        lines.append("     For a suggested match, option 3 is just:")
        lines.append(f'                                    python "$H" resolve --work {work} {ids}')
    return lines


def _in_mode(kind: str, mode: str) -> bool:
    if mode == "figures":
        return kind in (*FIGURE_KINDS, "label")
    if mode == "narrative":
        return kind in ("narrative", "label")
    return True


def _after_check(work: Path, req: dict, state: dict, results: list[dict]) -> int:
    P = _paths(work)
    for r in results:
        if r["state"] in SURE and not _in_mode(r["kind"], req["mode"]):
            r["state_found"] = r["state"]
    _save_json(P["check"], results)
    open_items = [
        r for r in results if r["state"] not in SURE and r["state"] not in (STATE_NEEDS_DATA, STATE_SKIPPED)
    ]
    if open_items:
        state["stage"] = "paused"
        _save_json(P["state"], state)
        print("\n".join(paused_text(results, work)))
        return 3
    state["stage"] = "data" if not P["payload"].is_file() else "ready"
    _save_json(P["state"], state)
    sure = [r for r in results if r["state"] in SURE]
    left = {STATE_NEEDS_DATA: "not in the payload", STATE_SKIPPED: "skipped"}
    counts = [f"{n} {left[s]}" for s in left if (n := len([r for r in results if r["state"] == s]))]
    print(
        f"DECK CHECK: {len(sure)} of {len(results)} targets sure"
        + (f"; {', '.join(counts)} (left as they are)" if counts else "")
    )
    for r in results:
        if r["state"] in left:
            print(f"LEFT: {r['id']}: {r['message']}")
        if r["notes"]:
            print(f"NOTE: {r['id']}: {'; '.join(r['notes'])}")
    if state["stage"] == "ready":
        return _ready(work, req, state)
    print("STATUS: NEEDS DATA")
    win = req["window"]
    prior = f"  |  prior {win['prior_period_start']} to {win['prior_period_end']}" if win.get("prior_period_start") else ""
    print(f"window:   {win['period_start']} to {win['period_end']}{prior}  (calendar days, both inclusive)")
    print(f"read it:  {_read_hint(work, 'recipe-call')}")
    print(f"then:     call {RECIPE_TOOL} with exactly the arguments it gives; save each part to {P['parts']}/part-<n>.json")
    print(f'ingest:   python "$H" ingest --work {work}')
    return 0


def cmd_start(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    P = _paths(work)
    if P["request"].is_file() and not args.force:
        print(f"ERROR: {work} already holds a run. Use a new --work folder, or --force to start again.")
        return 2
    rf = load_file(args.file)
    notes = []
    if rf.template:
        if not args.answers:
            params = "; ".join(f"{p.get('name')}: {p.get('ask')}" for p in rf.parameters)
            raise OptionError(f"this is a template. Ask the user, then pass --answers: {params}")
        filled, notes = fill_template(rf, _json_arg(args.answers, "answers") or {})
        rf = RecipeFile(filled, rf.path)
    problems = rf.problems()
    if problems:
        raise OptionError("the recipe file cannot run: " + "; ".join(problems))
    if rf.deck_map is None:
        raise OptionError("this recipe file has no deck map yet. Draw one first: map, map-check, map-accept.")
    mode = args.mode
    start = _parse_day(args.period_start, "--period-start")
    end = _parse_day(args.period_end, "--period-end")
    if end < start:
        raise OptionError("the period ends before it starts")
    if bool(args.prior_start) != bool(args.prior_end):
        raise OptionError("give both --prior-start and --prior-end, or neither")
    if args.prior_start:
        prior = (_parse_day(args.prior_start, "--prior-start"), _parse_day(args.prior_end, "--prior-end"))
    else:
        prior = default_prior(start, end, str(rf.brief.get("comparison") or ""))
    deck = Path(args.deck) if args.deck else rf.bundled_deck()
    if deck is None:
        raise OptionError("attach last period's deck and pass --deck (this recipe file ships no deck of its own)")
    prs, size = open_deck(deck)
    if work.exists() and args.force:
        shutil.rmtree(work)
    P["inputs"].mkdir(parents=True, exist_ok=True)
    deck_copy = P["inputs"] / deck.name
    shutil.copy2(deck, deck_copy)
    _save_json(P["file"], rf.raw)
    _save_json(P["map"], rf.deck_map)
    win = {
        "period_start": start.isoformat(),
        "period_end": end.isoformat(),
        "prior_period_start": prior[0].isoformat() if prior else None,
        "prior_period_end": prior[1].isoformat() if prior else None,
    }
    call: dict[str, Any] = {
        "recipe": rf.recipe,
        "recipe_hash": rf.recipe_sha256(),
        "mode": "run",
        "detail": "figures",
        "period_start": win["period_start"],
        "period_end": win["period_end"],
    }
    if prior:
        call["prior_start"], call["prior_end"] = win["prior_period_start"], win["prior_period_end"]
    req = {
        "version": VERSION,
        "name": rf.name,
        "report_type": rf.recipe["report_type"],
        "client": rf.client,
        "mode": mode,
        "window": win,
        "recipe_sha256": rf.recipe_sha256(),
        "project_id": rf.recipe["project_id"],
        "deck": str(deck_copy),
        "deck_name": deck.name,
        "deck_sha256": file_sha256(deck_copy),
        "file_stem": rf.stem,
        "map_changes": [],
        "fill_notes": notes,
    }
    _save_json(P["request"], req)
    _write_task(
        work,
        "recipe-call",
        RECIPE_CALL_TASK.format(
            tool=RECIPE_TOOL, call=json.dumps(call, ensure_ascii=False), marker=PAYLOAD_MARKER, work=work
        ),
    )
    state: dict[str, Any] = {"stage": "check", "skipped": [], "accepted": {}}
    _save_json(P["state"], state)
    labels = _labels(req, rf)
    print(f"report:   {rf.name}" + (f" for {rf.client}" if rf.client else ""))
    print(
        f"period:   {labels['period_label']} ({win['period_start']} to {win['period_end']})"
        + (
            f"  |  compared with {labels['prior_label']} ({win['prior_period_start']} to {win['prior_period_end']})"
            if prior
            else "  |  no comparison"
        )
    )
    print(f"mode:     {mode}")
    print(f"deck:     {deck.name} ({len(prs.slides)} slides, {size:.1f} MB)")
    for n in notes:
        print(f"NOTE: {n}")
    if size > MAX_FILE_MB:
        print(f"WARNING: the deck is over {MAX_FILE_MB} MB; the sandbox may refuse to hand back a file this large.")
    results = deck_check(inventory(prs), rf.deck_map)
    return _after_check(work, req, state, results)


def cmd_resolve(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    req, state = _load_run(work)
    P = _paths(work)
    mp = _load_json(P["map"])
    rf = RecipeFile(_load_json(P["file"]))
    if args.deck:
        deck = Path(args.deck)
        prs, _ = open_deck(deck)
        copy_to = P["inputs"] / deck.name
        if deck.resolve() != copy_to.resolve():
            shutil.copy2(deck, copy_to)
        req.update(deck=str(copy_to), deck_name=deck.name, deck_sha256=file_sha256(copy_to))
        _save_json(P["request"], req)
        print(f"deck:     checking the new upload, {deck.name}")
    else:
        prs, _ = open_deck(Path(req["deck"]))
    slides = inventory(prs)
    if args.map:
        try:
            edited = _load_json(Path(args.map))
        except (OSError, json.JSONDecodeError) as exc:
            print(f"ERROR: the edited map cannot be read: {exc}")
            return 2
        errors, _ = validate_map(
            edited,
            payload_catalogue(rf.recipe, edited.get("lists") if isinstance(edited, dict) else None),
            sections=set(rf.sections()),
            labels=rf.label_keys(),
        )
        if errors:
            print("STATUS: MAP NOT VALID")
            for e in errors:
                print(f"  - {e}")
            print("Fix the edited map and run resolve --map again. The run's map is unchanged.")
            return 2
        old = {t["id"]: t for t in mp["targets"]}
        new_ids = {t["id"] for t in edited["targets"]}
        changed = [t["id"] for t in edited["targets"] if old.get(t["id"]) != t]
        removed = [tid for tid in old if tid not in new_ids]
        for t in edited["targets"]:
            if t["id"] in changed:  # its fingerprint is taken again, from this deck
                t.pop("expect", None)
                t.pop("budget", None)
                t["shape"].pop("position", None)
        keep = {k: v for k, v in mp.items() if k not in ("targets", "map_version")}
        mp = {**enrich_map(edited, slides), **keep}
        if changed or removed:
            req["map_changes"].append(
                "map edited with the user: "
                + ", ".join(
                    [
                        *(f"{tid} changed" if tid in old else f"{tid} added" for tid in changed),
                        *(f"{tid} removed" for tid in removed),
                    ]
                )
            )
    results = deck_check(slides, mp)
    by_id = {r["id"]: r for r in results}
    for tid in args.accept or []:
        r = by_id.get(tid)
        if r is None:
            print(f"ERROR: no target {tid!r}")
            return 2
        if r["state"] != STATE_RENAMED:
            print(f"ERROR: {tid} has no suggested match to accept (it is {r['state']})")
            return 2
        sug = r["suggestion"]
        t = next(t for t in mp["targets"] if t["id"] == tid)
        before = f'slide {t["slide"]["number"]} "{t["shape"]["name"]}"'
        shape = next(s for s in slides[sug["slide"] - 1]["shapes"] if s["id"] == sug["id"])
        new_title = (slides[sug["slide"] - 1]["title"] or None) if t["slide"].get("title") else None
        t["slide"] = {"number": sug["slide"], "title": new_title}
        t["shape"] = {"name": shape["name"], "id": shape["id"], "position": {"left": shape["left"], "top": shape["top"]}}
        req["map_changes"].append(f'{tid}: {before} → slide {sug["slide"]} "{shape["name"]}" (accepted by the user)')
    skip = set(state.get("skipped") or []) | set(args.skip or [])
    results = deck_check(slides, mp)
    if args.sure_only:
        skip |= {r["id"] for r in results if r["state"] not in SURE and r["state"] != STATE_NEEDS_DATA}
    for r in results:
        if r["id"] in skip and r["state"] not in SURE:
            r["message"] = f"{r['what']}: left as it is ({r['state']}: {r['message']})"
            r["skipped_state"] = r["state"]
            r["state"] = STATE_SKIPPED
    state["skipped"] = sorted(skip)
    _save_json(P["map"], mp)
    _save_json(P["request"], req)
    if req["map_changes"]:
        print("MAP UPDATED: " + "; ".join(req["map_changes"]))
    return _after_check(work, req, state, results)


# ---------------------------------------------------------------------------
# ingest: each part's check, the payload's SHA-256, the recipe and the period
# ---------------------------------------------------------------------------


def find_parts(value: Any, into: list[dict[str, Any]], depth: int = 0) -> None:
    if depth > 8:
        return
    if isinstance(value, dict):
        if PAYLOAD_MARKER in value and isinstance(value.get("items"), list):
            into.append(value)
            return
        for item in value.values():
            find_parts(item, into, depth + 1)
    elif isinstance(value, list):
        for item in value:
            find_parts(item, into, depth + 1)
    elif isinstance(value, str) and PAYLOAD_MARKER in value:
        try:
            find_parts(json.loads(value), into, depth + 1)
        except json.JSONDecodeError:
            return


def read_part_file(path: Path) -> list[dict[str, Any]] | None:
    try:
        text = path.read_text(encoding="utf-8-sig").strip()
    except (OSError, UnicodeDecodeError):
        return None
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", text)
    try:
        value = json.loads(text)
    except json.JSONDecodeError:
        return None
    found: list[dict[str, Any]] = []
    find_parts(value, found)
    return found


def join_parts(parts: list[dict[str, Any]]) -> Any:
    """The payload the parts carry (the same join as the connector's transport.join_parts)."""
    payload: Any = None
    for part in sorted(copy.deepcopy(parts), key=lambda p: p["part"]):
        for item in part["items"]:
            path = item["path"]
            if not path:
                payload = item["value"]
                continue
            holder = payload
            for key in path[:-1]:
                holder = holder[key]
            if "extend" in item:
                holder[path[-1]].extend(item["extend"])
            else:
                holder[path[-1]] = item["value"]
    return payload


def payload_problems(payload: Any, req: dict) -> list[str]:
    if not isinstance(payload, dict):
        return ["the parts do not hold a payload object"]
    run = payload.get("run") if isinstance(payload.get("run"), dict) else {}
    period = payload.get("period") if isinstance(payload.get("period"), dict) else {}
    win = req["window"]
    problems = []
    if run.get("recipe_sha256") != req["recipe_sha256"]:
        problems.append("this payload was built from a different recipe than the one in the recipe file")
    if payload.get("report_type") != req["report_type"]:
        problems.append(f"this payload is for report {payload.get('report_type')!r}, not {req['report_type']!r}")
    if (period.get("start"), period.get("end")) != (win["period_start"], win["period_end"]):
        problems.append(
            f"this payload covers {period.get('start')} to {period.get('end')}, but the run is for "
            f"{win['period_start']} to {win['period_end']}"
        )
    wanted = (win["prior_period_start"], win["prior_period_end"])
    if (period.get("prior_start"), period.get("prior_end")) != wanted:
        problems.append(
            f"this payload compares with {period.get('prior_start')} to {period.get('prior_end')}, but the "
            f"run's comparison period is {win['prior_period_start']} to {win['prior_period_end']}"
        )
    return problems


def cmd_ingest(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    req, state = _load_run(work)
    P = _paths(work)
    if state.get("stage") == "paused":
        print("The deck check is still paused: settle it with resolve first.")
        return 3
    if state.get("stage") in ("ready", "text", "done"):
        print(f'The data for this run is already verified.  Next:  python "$H" status --work {work}')
        return 0
    files = [Path(f) for f in args.file or []]
    files += sorted(p for p in P["parts"].glob("*") if p.is_file()) if P["parts"].is_dir() else []
    found: list[tuple[float, dict]] = []
    unreadable = []
    for path in files:
        parts = read_part_file(path) if path.is_file() else None
        if parts is None:
            unreadable.append(path.name)
            continue
        found += [(path.stat().st_mtime, part) for part in parts]
    if not found:
        print("STATUS: NO PARTS")
        print(f"No payload part was found in {P['parts']}.")
        for name in unreadable:
            print(f"  {name}: not valid JSON. Save the part again, exactly as the tool returned it.")
        return 2
    newest = max(found, key=lambda f: f[0])[1][PAYLOAD_MARKER]
    good: dict[int, dict] = {}
    bad: set[int] = set()
    total = 0
    for _, part in found:
        if part[PAYLOAD_MARKER] != newest:
            continue
        number, of = part.get("part"), part.get("of")
        if not isinstance(number, int) or not isinstance(of, int):
            continue
        total = max(total, of)
        if sha256_of(part["items"])[:12] == part.get("check"):
            good[number] = part
        else:
            bad.add(number)
    bad -= set(good)
    missing = [n for n in range(1, total + 1) if n not in good and n not in bad]
    if bad or missing or not total:
        print("STATUS: PARTS INCOMPLETE")
        print(f"verified: {', '.join(map(str, sorted(good))) or 'none'}  (of {total})")
        if bad:
            print(
                f"changed in copying (the check does not match): {', '.join(map(str, sorted(bad)))}. Save each again, "
                "exactly as the tool returned it, from a raw string."
            )
        if missing:
            print(f"missing: {', '.join(map(str, missing))}")
        print(f'fetch a part again:  call {RECIPE_TOOL} with {{"mode": "part", "run_ref": "<run_ref>", "part": <n>}}')
        return 2
    payload = join_parts(list(good.values()))
    digest = sha256_of(payload)
    problems = [] if digest.startswith(newest) else ["the joined payload does not match the SHA-256 its parts carry"]
    problems = problems or payload_problems(payload, req)
    if problems:
        print("ERROR (data): " + "; ".join(problems) + ". Call the tool again with the task's arguments, exactly.")
        return 2
    P["payload"].write_text(canonical_json(payload), encoding="utf-8")
    req["payload"] = {
        "sha256": digest,
        "parts": total,
        "generated_at": (payload.get("run") or {}).get("generated_at"),
        "bcr_requests": (payload.get("run") or {}).get("bcr_requests"),
    }
    _save_json(P["request"], req)
    print(f"VERIFIED: {total} part(s), payload sha256 {digest}, pulled from Brandwatch at {req['payload']['generated_at']}")
    state["stage"] = "ready"
    _save_json(P["state"], state)
    return _ready(work, req, state)


# ---------------------------------------------------------------------------
# The narrative task: what each section's text answers, its fields and its room
# ---------------------------------------------------------------------------

NARRATIVE_TASK = """\
# Task: write the narrative

Write the text for each narrative box below, from this period's figures and the
brief. The script places it paragraph by paragraph in the deck's own formatting.

Write ONE JSON object with Python `json.dump` to

    {path}

mapping each target id to its list of paragraphs:

```json
{example}
```

then run:  python "$H" check-text --work {work}

Rules (the check enforces the first three):

- Every figure is a payload value below, printed as the fields show it or rounded
  the way a reader rounds (1,234,567 as 1.2M or 1.23 million; 16.44 as 16.4%). No
  arithmetic of your own: a difference or a ratio that is not a field is not written.
- Dates are days the payload holds (a peak day, the period's ends).
- Quote only text the payload holds (a headline, a post). Name only outlets,
  authors and brands the fields or allowed references hold.
- Stay within each box's room: at most its paragraphs, and about its characters.
  Nothing is shrunk to fit; over-long text is sent back.
- `**words**` make words bold, in the box's own bold style. No other markup.
- Follow the section's guidance: it is the user's own words. Write in the brief's
  voice. A cause is a hypothesis unless a mention says so. If the data cannot answer
  a section, say so in one sentence rather than fill it.

Voice: {voice}
Client: {client}. Period: {period}{prior}.
{intake}
{blocks}

## Allowed references (names you may use)

{refs}
Complete.
"""


def _brief_value(v: Any) -> str:
    if isinstance(v, float):
        return f"{v:g}" if abs(v) < 1e15 else str(v)
    return json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else str(v)


def field_lines(payload: dict, path: str, *, rows: int = 10) -> list[str]:
    v = resolve_path(payload, path)
    if v is _MISSING:
        return [f"- {path}: not in this payload"]
    if isinstance(v, list):
        out = [f"- {path}: {len(v)} row(s)"]
        for r in v[:rows]:
            if isinstance(r, dict):
                keep = {
                    k: x
                    for k, x in r.items()
                    if k not in ("top_mentions", "source_rows", "snippet", "post_id", "copies")
                    and not (isinstance(x, (dict, list)) and k != "by_sentiment")
                }
                out.append("    " + "; ".join(f"{k}: {_brief_value(x)}" for k, x in keep.items()))
            else:
                out.append(f"    {_brief_value(r)}")
        return out
    if isinstance(v, dict):
        return [f"- {path}: " + "; ".join(f"{k}: {_brief_value(x)}" for k, x in v.items())]
    return [f"- {path}: {_brief_value(v)}"]


def _intake_lines(rf: RecipeFile) -> str:
    """The user's intake, for the writer: answer it from the fields, never past them."""
    items = rf.intake()
    if not items:
        return ""
    lines = [
        "",
        "## The user's intake (their words)",
        "",
        "Where a section's guidance says to, answer these from that section's fields. A question or",
        "objective the fields cannot answer is named as such in one sentence, never guessed at.",
        "",
    ]
    lines += [f"- {i.get('ask') or i.get('name')}: {i['answer']}" for i in items]
    return "\n".join(lines) + "\n"


def narrative_task(work: Path, req: dict, rf: RecipeFile, mp: dict, results: dict, payload: dict) -> tuple[str, int]:
    labels = _labels(req, rf)
    sections = rf.sections()
    blocks = []
    example: dict[str, list[str]] = {}
    count = 0
    for t in mp["targets"]:
        if t["kind"] != "narrative" or results[t["id"]]["state"] not in SURE:
            continue
        count += 1
        sec = sections.get(t["data"]["section"], {})
        budget = t.get("budget") or {}
        r = results[t["id"]]
        lines = [
            f"## {t['id']}: {t['what']} (slide {r['slide']}, \"{r['shape']}\")",
            "",
            f"Section: {sec.get('title', t['data']['section'])}. It answers: {sec.get('answers', '')}",
            f"Guidance (the user's words): {sec.get('guidance') or '(none)'}",
            f"Room: up to {budget.get('paragraphs', '?')} paragraph(s), about {budget.get('chars', '?')} characters "
            f"(last period's text was {budget.get('template_chars', '?')}).",
            "Last period's text (for its shape, not its figures):",
        ]
        for i, p in enumerate(t.get("_now") or [], start=1):
            lines.append(f"  p{i}: {p}")
        lines.append("Fields this period:")
        for f in sec.get("fields") or []:
            lines += field_lines(payload, f)
        blocks.append("\n".join(lines))
        example[t["id"]] = ["First paragraph.", "Second paragraph."]
    refs = payload.get("allowed_references") or {}
    ref_lines = [
        f"- {k}: {', '.join(map(str, v[:40]))}" + (f" (+{len(v) - 40} more)" if len(v) > 40 else "")
        for k, v in refs.items()
        if isinstance(v, list) and v
    ]
    text = NARRATIVE_TASK.format(
        path=_paths(work)["narrative"],
        example=json.dumps(example, indent=2, ensure_ascii=False),
        work=work,
        voice=rf.brief.get("voice") or "(none given: plain and factual)",
        client=rf.client or "(none)",
        period=f"{labels['period_label']} ({req['window']['period_start']} to {req['window']['period_end']})",
        prior=f", compared with {labels['prior_label']}" if labels.get("prior_label") else "",
        intake=_intake_lines(rf),
        blocks="\n\n".join(blocks),
        refs="\n".join(ref_lines) or "(none)",
    )
    return text, count


def _with_current_text(mp: dict, results: dict, prs) -> dict:
    """The map with each narrative target's current paragraphs (for the task only)."""
    out = copy.deepcopy(mp)
    for t in out["targets"]:
        r = results.get(t["id"], {})
        if t["kind"] != "narrative" or r.get("state") not in SURE:
            continue
        shape = _shape_by_id(prs.slides[r["slide"] - 1], r["shape_id"])
        start = int(t["data"].get("from_paragraph", 1)) - 1
        t["_now"] = [" ".join(p.text.split()) for p in list(shape.text_frame.paragraphs)[start:]]
    return out


def _ready(work: Path, req: dict, state: dict) -> int:
    """With the deck checked and the data in: what each target will show, and the narrative task."""
    P = _paths(work)
    payload = _load_json(P["payload"])
    mp = _load_json(P["map"])
    rf = RecipeFile(_load_json(P["file"]))
    results = {r["id"]: r for r in _load_json(P["check"])}
    labels = _labels(req, rf)
    payload = derive_lists(payload, mp, labels, rf.dropped(), rf.language)
    lines = []
    data_issues = []
    mode = req["mode"]
    blanked = {t["id"] for t in mp["targets"] if empty_slot(t, labels, rf.dropped())}
    for t in mp["targets"]:
        r = results[t["id"]]
        if r["state"] not in SURE or not _in_mode(t["kind"], mode):
            continue
        if t["id"] in blanked:
            lines.append(f"  - {t['id']}: left empty ({empty_slot(t, labels, rf.dropped())})")
            continue
        if t["kind"] == "narrative":
            continue
        plan = plan_target(payload, t, labels, rf.dropped(), rf.language)
        if "error" in plan:
            data_issues.append(f"{t['id']}: {t['what']}: {plan['error']}")
        elif t["kind"] == "chart":
            lines.append(f"  - {t['id']}: {len(plan['categories'])} categories x {len(plan['values'])} series")
        elif t["kind"] == "table":
            shown = (
                f"{len(plan['cells'])} cell(s)"
                if "cells" in plan
                else f"{len(plan['rows'])} row(s)"
            )
            lines.append(f"  - {t['id']}: {shown}")
        else:
            lines.append(f'  - {t["id"]}: "{plan["text"]}"')
    warnings = [
        w.get("message", str(w)) if isinstance(w, dict) else str(w)
        for w in ((payload.get("diagnostics") or {}).get("warnings") or [])
    ]
    if lines:
        print("Figures and labels to write:")
        print("\n".join(lines))
    if data_issues:
        print("Will leave as they are (the data for this period does not fill them):")
        for d in data_issues:
            print(f"  - {d}")
    for w in warnings[:8]:
        print(f"DATA WARNING: {w}")
    wants_text = mode in ("everything", "narrative", "check") and any(
        t["kind"] == "narrative" and results[t["id"]]["state"] in SURE and t["id"] not in blanked
        for t in mp["targets"]
    )
    if wants_text:
        prs, _ = open_deck(Path(req["deck"]))
        text, n = narrative_task(
            work, req, rf, _with_current_text(_without(mp, blanked), results, prs), results, payload
        )
        parts = _write_task(work, "narrative", text)
        state["stage"] = "text"
        _save_json(P["state"], state)
        print("STATUS: NEEDS TEXT")
        print(f"task:     narrative ({n} box(es), {parts} part(s))")
        print(f"read it:  {_read_hint(work, 'narrative')}")
        print(f"write:    {P['narrative']}")
        print(f'check:    python "$H" check-text --work {work}')
        return 0
    print("STATUS: READY TO WRITE" if mode != "check" else "STATUS: CHECKED (check mode writes nothing)")
    if mode != "check":
        print(f'write:    python "$H" write --work {work}')
    return 0


def _text_check(work: Path, req: dict, state: dict) -> tuple[list[dict], list[str], dict]:
    P = _paths(work)
    if not P["narrative"].is_file():
        raise OptionError(f"no narrative yet: write {P['narrative']} as the narrative task says")
    try:
        narrative = _load_json(P["narrative"])
    except json.JSONDecodeError as exc:
        raise OptionError(f"{P['narrative'].name} is not valid JSON: {exc}") from None
    if not isinstance(narrative, dict):
        raise OptionError("the narrative file must be a JSON object: {target id: [paragraphs]}")
    rf = RecipeFile(_load_json(P["file"]))
    mp = _load_json(P["map"])
    results = {r["id"]: r for r in _load_json(P["check"])}
    payload = _load_json(P["payload"])
    labels = _labels(req, rf)
    payload = derive_lists(payload, mp, labels, rf.dropped(), rf.language)
    blanked = {t["id"] for t in mp["targets"] if empty_slot(t, labels, rf.dropped())}
    problems, warnings = check_narrative(
        _without(mp, blanked), results, narrative, payload, labels, state.get("accepted") or {}
    )
    known = {t["id"] for t in mp["targets"] if t["kind"] == "narrative"}
    warnings += [f"{k}: not a narrative target of the map; ignored" for k in narrative if k not in known]
    return problems, warnings, narrative


def cmd_check_text(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    req, state = _load_run(work)
    if state.get("stage") not in ("text", "ready", "done"):
        print(f'The data is not in yet.  Next:  python "$H" status --work {work}')
        return 2
    if args.accept:
        problems, _, _ = _text_check(work, req, state)
        by_id = {p["id"]: p for p in problems}
        for sid in args.accept:
            if sid not in by_id:
                print(f"ERROR: {sid} is not an open problem (check its id in the list)")
                return 2
            state.setdefault("accepted", {})[sid] = sha256_of(by_id[sid]["text"])[:12]
        _save_json(_paths(work)["state"], state)
        print(f"ACCEPTED by the user: {', '.join(args.accept)}")
    problems, warnings, _ = _text_check(work, req, state)
    for w in warnings:
        print(f"WARNING: {w}")
    if problems:
        print("STATUS: TEXT NOT PLACED")
        print("Each of these must be fixed in the narrative file, or accepted by the user:")
        for p in problems:
            print(f"  - {p['id']}: " + "; ".join(p["problems"]) + (f'\n      "{p["text"]}"' if p["text"] else ""))
        print(
            "Rewrite from the task's fields, or ask the user: a figure they gave themselves (not from Brandwatch) "
            f'can pass with  python "$H" check-text --work {work} --accept <id>'
        )
        return 3
    state["stage"] = "ready"
    state["text_ok"] = sha256_of(_load_json(_paths(work)["narrative"]))
    _save_json(_paths(work)["state"], state)
    print("STATUS: TEXT OK")
    if req["mode"] == "check":
        print("Check mode writes nothing.")
        return 0
    print(f'write:    python "$H" write --work {work}')
    return 0


# ---------------------------------------------------------------------------
# write
# ---------------------------------------------------------------------------

NOTES_HEADER = "Report recipe: not updated on this slide"
#: Earlier headers, still stripped from last period's notes (decks filled before the rename).
OLD_NOTES_HEADERS = ("Gray Matter: not updated on this slide",)


def _strip_notes(text: str) -> str:
    """The speaker notes without an earlier run's block (last period's deck carries one)."""
    blocks = re.split(r"\n\s*\n", text.strip()) if text.strip() else []
    return "\n\n".join(b for b in blocks if not b.lstrip().startswith((NOTES_HEADER, *OLD_NOTES_HEADERS)))


def set_slide_notes(slide, lines: list[str]) -> None:
    """Replace this run's block in a slide's notes; the user's own notes stay."""
    if not lines and not slide.has_notes_slide:
        return
    tf = slide.notes_slide.notes_text_frame
    existing = _strip_notes(tf.text)
    if not lines:
        if existing != tf.text.strip():
            tf.text = existing
        return
    text = "\n".join([NOTES_HEADER, *lines])
    tf.text = (existing + "\n\n" + text) if existing else text


def output_name(req: dict, label: str) -> str:
    stem = Path(req["deck_name"]).stem
    clean = re.sub(r"\s+", " ", re.sub(r"[^\w\- ]+", "", label.replace("–", "-"))).strip()
    months = "|".join(n for names in MONTH_NAMES.values() for n in names)
    prior = re.sub(r"(?i)\b(" + months + r")\b[\s\-_]+\d{4}", "", stem)
    prior = re.sub(r"(?i)\b(Q[1-4]|H[12])[\s\-_]+(FY)?\d{2,4}\b", "", prior)
    stem = re.sub(r"[\s\-_]{2,}", " ", prior).strip(" -_") or stem
    return f"{stem} - {clean}.pptx"


def cmd_write(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    req, state = _load_run(work)
    P = _paths(work)
    stage = state.get("stage")
    if stage == "paused":
        print("The deck check is paused: settle it with resolve first.")
        return 3
    if stage in ("check", "data"):
        print(f"The data is not in yet. {_read_hint(work, 'recipe-call')}, then ingest.")
        return 2
    if req["mode"] == "check":
        print("This run is check only: it writes nothing. Start a new run in another mode to write the deck.")
        return 2
    mp = _load_json(P["map"])
    rf = RecipeFile(_load_json(P["file"]))
    results = {r["id"]: r for r in _load_json(P["check"])}
    payload = _load_json(P["payload"])
    labels = _labels(req, rf)
    payload = derive_lists(payload, mp, labels, rf.dropped(), rf.language)
    mode = req["mode"]
    narrative: dict[str, list[str]] = {}
    text_warnings: list[str] = []
    if any(t["kind"] == "narrative" and results[t["id"]]["state"] in SURE for t in mp["targets"]) and _in_mode(
        "narrative", mode
    ):
        problems, text_warnings, narrative = _text_check(work, req, state)
        if problems:
            print("STATUS: TEXT NOT PLACED")
            for p in problems:
                print(f"  - {p['id']}: " + "; ".join(p["problems"]))
            print(f'Run  python "$H" check-text --work {work}  and settle each one first.')
            return 3
    prs, _ = open_deck(Path(req["deck"]))
    slides_before = inventory(prs)
    written, left, notes, failed, off = [], [], [], [], []
    per_slide_notes: dict[int, list[str]] = {}
    plans: dict[str, dict] = {}
    for t in mp["targets"]:
        r = results[t["id"]]
        if r["state"] not in SURE:
            left.append(f"{t['id']}: {r['message']}")
            slide_no = r.get("slide") or t["slide"]["number"]
            if 1 <= slide_no <= len(prs.slides):
                per_slide_notes.setdefault(slide_no, []).append(f"- {r['message']}")
            continue
        if not _in_mode(t["kind"], mode):
            off.append(t["id"])
            continue
        why = empty_slot(t, labels, rf.dropped())
        if why and t["kind"] in ("text", "label", "narrative"):
            shape = _shape_by_id(prs.slides[r["slide"] - 1], r["shape_id"])
            blank_target(shape, t)
            plans[t["id"]] = {"blanked": why}
            written.append(t["id"])
            notes.append(f"{t['id']}: left empty ({why})")
            continue
        if t["kind"] == "narrative":
            plan = {"paragraphs": narrative[t["id"]]}
        else:
            plan = plan_target(payload, t, labels, rf.dropped(), rf.language)
        if "error" in plan:
            msg = f"{t['what']}: not updated, {plan['error']}"
            left.append(f"{t['id']}: {msg}")
            per_slide_notes.setdefault(r["slide"], []).append(f"- {msg}")
            continue
        slide = prs.slides[r["slide"] - 1]
        shape = _shape_by_id(slide, r["shape_id"])
        snapshot = _snapshot(shape)
        try:
            if t["kind"] == "chart":
                n = write_chart(shape, t, plan)
                sers = list(shape.chart._chartSpace.plotArea.sers)
                vals = {_ser_name(s): _cache_points(s.find(_c("val")))[0] for s in sers}
                plan["written_values"] = vals
                plan["written_categories"] = _cache_points(sers[0].find(_c("cat")))[0]
                for name, want in plan["values"].items():
                    if (t.get("policy") or {}).get("rows", "fit") == "fit" and name in vals:
                        if not all(_close(a, b) for a, b in zip(vals[name][: len(want)], want)):
                            raise MapError(f"series {name!r} did not take the payload's values")
                if plan.get("skipped"):
                    n.append(f"{t['id']}: {plan['skipped']} left out (their template slots are empty)")
            elif t["kind"] == "table":
                n = write_table(shape, t, plan)
            elif t["kind"] == "narrative":
                n = write_narrative(shape, t, plan["paragraphs"])
            else:
                n = write_spot(shape, t, plan)
        except Exception as exc:  # noqa: BLE001 - one target never stops the others
            _restore(shape, snapshot)
            failed.append(f"{t['id']}: {t['what']}: could not be written ({exc}); left as it was")
            per_slide_notes.setdefault(r["slide"], []).append(f"- {t['what']}: could not be written ({exc})")
            continue
        plans[t["id"]] = plan
        written.append(t["id"])
        notes += n
    for slide_no, slide in enumerate(prs.slides, start=1):
        set_slide_notes(slide, per_slide_notes.get(slide_no, []))
    P["output"].mkdir(parents=True, exist_ok=True)
    out_path = P["output"] / output_name(req, labels["period_label"])
    prs.save(str(out_path))

    # Read everything back from the saved file.
    Presentation = _pptx()
    try:
        saved = Presentation(str(out_path))
    except Exception as exc:  # noqa: BLE001
        print(f"ERROR: the written deck does not open again ({exc}). It was not delivered.")
        out_path.unlink(missing_ok=True)
        return 2
    audit_problems = []
    for tid in written:
        t = next(x for x in mp["targets"] if x["id"] == tid)
        audit_problems += [f"{tid}: {p}" for p in audit_target(saved, results[tid], t, plans[tid])]
    with zipfile.ZipFile(out_path) as zf:
        corrupt = zf.testzip()
    if corrupt:
        audit_problems.append(f"the file has a damaged part: {corrupt}")

    outputs = [out_path]
    if req["map_changes"]:
        raw = _load_json(P["file"])
        raw["deck_map"] = mp
        dest = P["output"] / f"{req.get('file_stem') or RecipeFile(raw).stem}.recipe.json"
        _save_json(dest, raw)
        outputs.append(dest)
    pay_out = P["output"] / "data-payload.json"
    shutil.copy2(P["payload"], pay_out)
    outputs.append(pay_out)
    accepted = state.get("accepted") or {}
    rn = run_notes(req, rf, labels, mp, written, left, failed, off, notes, audit_problems, accepted, text_warnings,
                   pictures_by_slide(slides_before))
    (P["output"] / "run-notes.md").write_text(rn, encoding="utf-8")
    outputs.append(P["output"] / "run-notes.md")
    state["stage"] = "done"
    state["outputs"] = [str(p) for p in outputs]
    _save_json(P["state"], state)
    print("STATUS: DONE" if not audit_problems else "STATUS: DONE WITH PROBLEMS")
    print(f"updated:  {len(written)} of {len(mp['targets'])} targets" + (f" ({mode} only)" if mode != "everything" else ""))
    if left or failed:
        print(f"left as they were: {len(left) + len(failed)} (listed in the run notes and in the slides' notes)")
    if audit_problems:
        print("AUDIT: what the saved deck reads back does not match what was written:")
        for p in audit_problems:
            print(f"  - {p}")
    print("files:")
    for p in outputs:
        print(f"  {p}")
    print(f'notes:    python "$H" show --work {work} notes')
    return 0


def run_notes(req, rf, labels, mp, written, left, failed, off, notes, audit_problems, accepted, warnings, pictures):
    win = req["window"]
    pay = req.get("payload") or {}
    by_id = {t["id"]: t for t in mp["targets"]}
    lines = [
        f"# Report recipe run notes: {rf.name}" + (f" for {rf.client}" if rf.client else ""),
        "",
        f"- Period: {labels['period_label']} ({win['period_start']} to {win['period_end']})"
        + (
            f"; compared with {labels['prior_label']} ({win['prior_period_start']} to {win['prior_period_end']})"
            if win.get("prior_period_start")
            else ""
        ),
        f"- Deck: {req['deck_name']}" + (f"; run mode: {req['mode']}" if req["mode"] != "everything" else ""),
        f"- Data: Brandwatch project {req['project_id']}, {pay.get('parts', '?')} verified part(s)"
        + (f", pulled {pay['generated_at']}" if pay.get("generated_at") else ""),
        f"- Payload sha256: {pay.get('sha256', '')}",
        "",
        f"## Updated ({len(written)} of {len(mp['targets'])})",
        "",
    ]
    lines += [
        f"- {by_id[i]['what']} (slide {by_id[i]['slide']['number']}"
        + (", text written from the payload" if by_id[i]["kind"] == "narrative" else "")
        + ")"
        for i in written
    ] or ["- nothing"]
    if left or failed:
        lines += ["", "## Not updated (left exactly as they were)", ""]
        lines += [f"- {x}" for x in [*left, *failed]]
    if off:
        lines += ["", f"## Not in this run's mode ({req['mode']})", ""]
        lines += [f"- {by_id[i]['what']}" for i in off]
    if accepted:
        lines += ["", "## Sentences you accepted (figures not from the payload)", ""]
        lines += [f"- {sid}" for sid in sorted(accepted)]
    if warnings:
        lines += ["", "## Text warnings", ""]
        lines += [f"- {w}" for w in warnings]
    if req.get("map_changes"):
        lines += ["", "## Deck map changes (accepted by you; saved in the recipe file)", ""]
        lines += [f"- {x}" for x in req["map_changes"]]
    if req.get("fill_notes"):
        lines += ["", "## Template", ""]
        lines += [f"- {x}" for x in req["fill_notes"]]
    if notes:
        lines += ["", "## Notes", ""]
        lines += [f"- {x}" for x in notes]
    if pictures:
        lines += ["", "## Pictures (never refreshed)", ""]
        lines += [f"- Slide {n}: {', '.join(names)}" for n, names in pictures.items()]
    lines += ["", "## Read-back check", ""]
    if audit_problems:
        lines += [f"- PROBLEM: {x}" for x in audit_problems]
    else:
        lines.append(
            "- Every updated chart, table, figure and text box reads back as written, including each chart's "
            "own workbook (Edit Data shows the new figures). The file reopens."
        )
    lines += [
        "",
        "Look at the deck in PowerPoint before it goes out: the script checks what a chart holds, "
        "not how it looks.",
    ]
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------------------
# show / status
# ---------------------------------------------------------------------------


def cmd_show(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    P = _paths(work)
    path = P["output"] / "run-notes.md" if args.what == "notes" else P["tasks"] / f"{args.what}.md"
    if not path.is_file():
        print(f"ERROR: nothing called {args.what!r} in {work}")
        return 2
    _print_part(path.read_text(encoding="utf-8"), args.part)
    return 0


def cmd_status(args: argparse.Namespace) -> int:
    work = Path(args.work).resolve()
    req, state = _load_run(work)
    stage = state.get("stage")
    print(f"run:      {req['name']}, {req['window']['period_start']} to {req['window']['period_end']}, deck {req['deck_name']}")
    print(f"stage:    {stage} (mode {req['mode']})")
    nxt = {
        "check": f'python "$H" resolve --work {work}',
        "paused": f'settle the pause:  python "$H" resolve --work {work} (--sure-only | --deck NEW | --map EDITED | --accept ID)',  # noqa: E501
        "data": _read_hint(work, "recipe-call") + f"   then ingest --work {work}",
        "text": _read_hint(work, "narrative") + f'   then  python "$H" check-text --work {work}',
        "ready": f'python "$H" write --work {work}',
        "done": f'python "$H" show --work {work} notes   (files: ' + ", ".join(state.get("outputs", [])) + ")",
    }.get(stage, "")
    print(f"next:     {nxt}")
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="report_recipes.py", description=(__doc__ or "").split("\n\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("locate").set_defaults(fn=cmd_locate)

    p = sub.add_parser("inspect")
    p.add_argument("--file", required=True)
    p.add_argument("--deck")
    p.set_defaults(fn=cmd_inspect)

    p = sub.add_parser("inventory")
    p.add_argument("--deck", required=True)
    p.add_argument("--part", type=int, default=1)
    p.add_argument("--cells", type=int, default=3)
    p.set_defaults(fn=cmd_inventory)

    p = sub.add_parser("pack")
    p.add_argument("--out", required=True)
    p.add_argument("--base", help="an existing recipe file: the parts not given come from it")
    p.add_argument("--name")
    p.add_argument("--brief")
    p.add_argument("--recipe")
    p.add_argument("--sha", help="the recipe_sha256 a validate call returned")
    p.add_argument("--map")
    p.add_argument("--built")
    p.set_defaults(fn=cmd_pack)

    p = sub.add_parser("fill")
    p.add_argument("--file", required=True)
    p.add_argument("--answers", required=True)
    p.add_argument("--out", required=True)
    p.set_defaults(fn=cmd_fill)

    p = sub.add_parser("map")
    p.add_argument("--work", required=True)
    p.add_argument("--file", required=True)
    p.add_argument("--deck")
    p.set_defaults(fn=cmd_map)

    p = sub.add_parser("map-check")
    p.add_argument("--work", required=True)
    p.add_argument("--file", required=True)
    p.set_defaults(fn=cmd_map_check)

    p = sub.add_parser("map-accept")
    p.add_argument("--work", required=True)
    p.set_defaults(fn=cmd_map_accept)

    p = sub.add_parser("start")
    p.add_argument("--work", required=True)
    p.add_argument("--file", required=True)
    p.add_argument("--deck", help="last period's deck; a template's own deck when left out")
    p.add_argument("--period-start", required=True)
    p.add_argument("--period-end", required=True)
    p.add_argument("--prior-start")
    p.add_argument("--prior-end")
    p.add_argument("--mode", default="everything", choices=RUN_MODES)
    p.add_argument("--answers", help="a template's answers, as a JSON file {parameter: answer}")
    p.add_argument("--force", action="store_true")
    p.set_defaults(fn=cmd_start)

    p = sub.add_parser("resolve")
    p.add_argument("--work", required=True)
    p.add_argument("--accept", action="append")
    p.add_argument("--skip", action="append")
    p.add_argument("--sure-only", action="store_true")
    p.add_argument("--deck")
    p.add_argument("--map", help="an edited copy of the run's deck_map.json (changes the user agreed)")
    p.set_defaults(fn=cmd_resolve)

    p = sub.add_parser("ingest")
    p.add_argument("--work", required=True)
    p.add_argument("--file", action="append")
    p.set_defaults(fn=cmd_ingest)

    p = sub.add_parser("check-text")
    p.add_argument("--work", required=True)
    p.add_argument("--accept", action="append", help="a problem id the user accepted")
    p.set_defaults(fn=cmd_check_text)

    p = sub.add_parser("write")
    p.add_argument("--work", required=True)
    p.set_defaults(fn=cmd_write)

    p = sub.add_parser("show")
    p.add_argument("--work", required=True)
    p.add_argument("what")
    p.add_argument("--part", type=int, default=1)
    p.set_defaults(fn=cmd_show)

    p = sub.add_parser("status")
    p.add_argument("--work", required=True)
    p.set_defaults(fn=cmd_status)

    args = ap.parse_args(argv)
    try:
        return args.fn(args)
    except (OptionError, MapError) as exc:
        print(f"ERROR: {exc}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
