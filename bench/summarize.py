"""Summarize a task's runs, bench/results/TASK, as Markdown, from each
run's run.json: per model and method, what a run took -- input tokens,
cache writes, cache reads, output tokens and their total, the cost,
turns, renders and minutes -- as mean, sd, median, min and max; each
model's other methods against its pikslide; how many runs finished;
what they ran (effort, Claude Code, pikslide, --help llm), so that runs
made from different ones show; and each thing a run shouldn't have
done, or that went wrong round it (a render PowerPoint didn't make)."""

from __future__ import annotations

import argparse
import json
import statistics
from pathlib import Path

BENCH = Path(__file__).resolve().parent
RESULTS = BENCH / "results"
METHODS = ("pikslide", "python-pptx", "raw-xml")
MODELS = ("claude-opus-5-5", "claude-haiku-5-5")
METRICS = (("input", "input tokens"), ("cache_write", "cache writes"), ("cache_read", "cache reads"),
           ("output", "output tokens"), ("total", "total tokens"), ("cost", "cost (USD, API rates)"),
           ("turns", "turns"), ("renders", "renders"), ("minutes", "minutes"))


def read_run(path: Path) -> dict:
    run = json.loads((path / "run.json").read_text(encoding="utf-8"))
    tokens = {"input": run["input_tokens"], "cache_write": run["cache_write_tokens"],
              "cache_read": run["cache_read_tokens"], "output": run["output_tokens"]}
    return {**run, **tokens, "total": sum(tokens.values()), "cost": run["cost_usd"], "minutes": run["seconds"] / 60}


def fmt(key: str, x: float) -> str:
    if key == "cost":
        # a light model's runs cost cents
        return f"{x:.3f}" if x < 0.1 else f"{x:.2f}"
    if key in ("turns", "renders", "minutes"):
        return f"{x:.1f}"
    return f"{x:,.0f}"


def model_order(model: str) -> tuple:
    return (MODELS.index(model), "") if model in MODELS else (len(MODELS), model)


def short(model: str) -> str:
    return model.removeprefix("claude-")


def cell(rs: list[dict], key: str) -> str:
    xs = [r[key] for r in rs]
    sd = statistics.stdev(xs) if len(xs) > 1 else 0.0
    return (f"{fmt(key, statistics.mean(xs))} ± {fmt(key, sd)}; {fmt(key, statistics.median(xs))}; "
            f"{fmt(key, min(xs))}–{fmt(key, max(xs))}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--task", default="fizzbuzz", help="the task (default: fizzbuzz)")
    results = RESULTS / parser.parse_args().task
    runs = sorted((read_run(p) for p in results.glob("*/*/[0-9][0-9]") if (p / "run.json").exists()),
                  key=lambda r: (model_order(r["model"]), METHODS.index(r["method"]), r["round"]))
    if not runs:
        raise SystemExit(f"no runs in {results}")
    # {model: {method: runs}}
    by_model: dict[str, dict[str, list[dict]]] = {}
    for r in runs:
        by_model.setdefault(r["model"], {}).setdefault(r["method"], []).append(r)

    print("## Runs\n")
    print("| model | method | runs | finished | timed out | effort | Claude Code | pikslide | --help llm |")
    print("|---|---|---:|---:|---:|---|---|---|---|")
    for model, by_method in by_model.items():
        for m, rs in by_method.items():
            # more than one value in a column: runs made from different ones
            seen = {k: ", ".join(dict.fromkeys(str(r.get(k)) for r in rs))
                    for k in ("effort", "claude_version", "pikslide_version", "help_llm_sha256")}
            print(f"| {short(model)} | {m} | {len(rs)} | {sum(r['finished'] for r in rs)} | "
                  f"{sum(r['timed_out'] for r in rs)} | {seen['effort']} | "
                  f"{seen['claude_version'].removesuffix(' (Claude Code)')} | "
                  f"{seen['pikslide_version'].removeprefix('pikslide ')} | "
                  f"{seen['help_llm_sha256'] if m == 'pikslide' else '–'} |")

    for model, by_method in by_model.items():
        print(f"\n## {model}: per run (mean ± sd; median; min–max)\n")
        print("| | " + " | ".join(by_method) + " |")
        print("|---|" + "---:|" * len(by_method))
        for key, label in METRICS:
            print(f"| {label} | " + " | ".join(cell(rs, key) for rs in by_method.values()) + " |")

    # each model's other methods against its own pikslide runs
    columns = [(model, m, by_method) for model, by_method in by_model.items() if "pikslide" in by_method
               for m in by_method if m != "pikslide"]
    if columns:
        print("\n## Against pikslide, by model (ratio of means)\n")
        print("| | " + " | ".join(f"{short(model)} {m}" for model, m, _ in columns) + " |")
        print("|---|" + "---:|" * len(columns))
        for key, label in METRICS:
            cells = []
            for _, m, by_method in columns:
                b = statistics.mean(r[key] for r in by_method["pikslide"])
                cells.append(f"{statistics.mean(r[key] for r in by_method[m]) / b:.2f}×" if b else "–")
            print(f"| {label} | " + " | ".join(cells) + " |")

    flagged = [r for r in runs if r["flags"]]
    print("\n## Flags\n")
    if not flagged:
        print("none")
    for r in flagged:
        for flag in r["flags"]:
            print(f"- {short(r['model'])} {r['method']} {r['round']:02d}: {flag}")


if __name__ == "__main__":
    main()
