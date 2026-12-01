"""Score reviewed Brandwatch QA counts with no external dependencies."""

import argparse
import json
import math
import random
import sys
from pathlib import Path

BUCKETS = ("core", "peripheral", "legacy", "irrelevant", "excluded")


def number(value, label):
    if type(value) not in (int, float) or not math.isfinite(value) or value < 0:
        raise ValueError(f"{label} must be a nonnegative finite number")
    return value


def labels(value, label):
    if not isinstance(value, dict) or set(value) != set(BUCKETS):
        raise ValueError(f"{label} must contain {', '.join(BUCKETS)}")
    counts = tuple(value[key] for key in BUCKETS)
    if any(type(count) is not int or count < 0 for count in counts):
        raise ValueError(f"{label} counts must be nonnegative integers")
    return counts


def load_data(data):
    if not isinstance(data, dict):
        raise ValueError("the input must be a JSON object")
    kept = number(data.get("kept"), "kept")
    coverage = number(data.get("coverage"), "coverage")
    if coverage > 1:
        raise ValueError("coverage must be a fraction from 0 to 1")
    gate = data.get("recall_gate")
    if gate not in (None, "core", "broad"):
        raise ValueError("recall_gate must be core, broad or null")
    verified = data.get("qa_verified", False)
    if type(verified) is not bool:
        raise ValueError("qa_verified must be true or false")
    live = labels(data.get("live"), "live")
    if not isinstance(data.get("missed"), list):
        raise ValueError("missed must be a list of strata")
    strata = {}
    for entry in data["missed"]:
        if not isinstance(entry, dict):
            raise ValueError("each missed stratum must be a JSON object")
        name = entry.get("name")
        if not isinstance(name, str) or not name.strip() or name in strata:
            raise ValueError("stratum names must be nonempty and unique")
        size = number(entry.get("size"), f"{name}.size")
        counts = labels(entry.get("labels"), name)
        if size == 0 and sum(counts):
            raise ValueError(f"{name}: a zero-size stratum cannot have draws")
        strata[name] = (size, counts)
    return kept, coverage, gate, verified, live, strata


def rate(counts, selected):
    determinate = sum(counts[:-1])
    return sum(counts[index] for index in selected) / determinate if determinate else None


def recall(kept, live, strata, *, core_only):
    selected = (0,) if core_only else (0, 1, 2)
    live_rate = rate(live, selected)
    if live_rate is None:
        return None
    found = kept * live_rate
    missed_selected = (0,) if core_only else (0, 1)
    missed = 0.0
    for size, counts in strata:
        if size:
            missed_rate = rate(counts, missed_selected)
            if missed_rate is None:
                return None
            missed += size * missed_rate
    total = found + missed
    return found / total if total else None


def wilson(successes, n):
    if not n:
        return None
    z = 1.959963984540054
    p = successes / n
    denominator = 1 + z * z / n
    center = (p + z * z / (2 * n)) / denominator
    margin = z * math.sqrt((p * (1 - p) + z * z / (4 * n)) / n) / denominator
    return [max(0, center - margin), min(1, center + margin)]


def resample(counts, rng):
    sample = [0] * len(counts)
    if sum(counts):
        for index in rng.choices(range(len(counts)), weights=counts, k=sum(counts)):
            sample[index] += 1
    return sample


def percentile(ordered, probability):
    index = (len(ordered) - 1) * probability
    low = math.floor(index)
    high = math.ceil(index)
    return ordered[low] + (ordered[high] - ordered[low]) * (index - low)


def intervals(kept, live, strata, points, iterations, seed):
    rng = random.Random(seed)
    scores = {kind: [] for kind, point in points.items() if point is not None}
    if scores:
        for _ in range(iterations):
            drawn_live = resample(live, rng)
            drawn_strata = [(size, resample(counts, rng)) for size, counts in strata]
            for kind, results in scores.items():
                value = recall(kept, drawn_live, drawn_strata, core_only=kind == "core")
                if value is not None:
                    results.append(value)
    report = {}
    for kind in points:
        ordered = sorted(scores.get(kind, []))
        interval = [percentile(ordered, p) for p in (0.025, 0.975)] if ordered else None
        report[kind] = {"ci95": interval, "valid_resamples": len(ordered)}
    return report


def score(data, iterations, seed):
    kept, coverage, gate, verified, live, strata = load_data(data)
    groups = list(strata.values())
    relevance = rate(live, (0, 1, 2))
    recall_points = {
        "core": recall(kept, live, groups, core_only=True),
        "broad": recall(kept, live, groups, core_only=False),
    }
    recall_intervals = intervals(kept, live, groups, recall_points, iterations, seed)
    warnings = []
    for name, (size, counts) in strata.items():
        relevant = sum(counts[:2])
        if size > 0 and 0 < relevant < 10:
            warnings.append(f"{name}: only {relevant} core or peripheral misses were drawn")
        if size > 0 and relevant == 0 and sum(counts[:-1]):
            warnings.append(f"{name}: zero observed relevant misses can make the interval optimistic")
    for kind, interval in recall_intervals.items():
        if recall_points[kind] is not None and interval["valid_resamples"] < iterations:
            warnings.append(f"{kind}: some bootstrap replicates were undefined")
    missed_draws = sum(sum(counts) for _, counts in groups)
    gate_score = recall_points.get(gate)
    reasons = []
    if not verified:
        reasons.append("QA design and evidence are not verified")
    if coverage < 0.97:
        reasons.append("net coverage is below 97%")
    if sum(live) < 400 or missed_draws < 400:
        reasons.append("sign-off requires at least 400 live draws and 400 missed draws")
    if gate is None:
        reasons.append("no Recall gate selected")
    if relevance is None or gate_score is None:
        reasons.append("one or more gate metrics are unavailable")
    verdict = "pending"
    if not reasons:
        verdict = "pass" if relevance > 0.95 and gate_score > 0.95 else "fail"
    return {
        "relevance": {"estimate": relevance, "ci95": wilson(sum(live[:3]), sum(live[:-1]))},
        "core_recall": {"estimate": recall_points["core"], **recall_intervals["core"]},
        "broad_recall": {"estimate": recall_points["broad"], **recall_intervals["broad"]},
        "coverage": coverage,
        "kept": kept,
        "live_draws": sum(live),
        "live_excluded": live[-1],
        "missed_draws": missed_draws,
        "missed_strata": {
            name: {"size": size, "draws": sum(counts), "excluded": counts[-1]}
            for name, (size, counts) in strata.items()
        },
        "bootstrap": {"replicates": iterations, "seed": seed},
        "sign_off": {"recall_gate": gate, "verdict": verdict, "pending_reasons": reasons},
        "warnings": warnings,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("counts", type=Path, help="JSON file of reviewed QA counts")
    parser.add_argument("--seed", type=int, default=2026)
    parser.add_argument("--replicates", type=int, default=4000)
    args = parser.parse_args()
    if args.replicates < 1:
        parser.error("--replicates must be positive")
    try:
        data = json.loads(args.counts.read_text(encoding="utf-8"))
        result = score(data, args.replicates, args.seed)
    except (OSError, ValueError, OverflowError) as error:
        print(f"Cannot score QA: {error}", file=sys.stderr)
        return 2
    print(json.dumps(result, indent=2, allow_nan=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
