"""Draw a task's runs, bench/results/TASK, as an SVG chart for report.md:
for each model (a row) and each of cost, output tokens and minutes (a
column), every method's mean as a bar and each run as a dot on it. Each
panel has its own scale, so read a panel's bars against each other, not
against another panel's. Light, or dark where the viewer asks for it.
Plain Python: no plotting library."""

from __future__ import annotations

import argparse
import math
import statistics
from decimal import Decimal
from pathlib import Path
from xml.sax.saxutils import escape

from summarize import METHODS, RESULTS, model_order, read_run

NAMES = {"pikslide": "pikslide", "python-pptx": "python-pptx", "raw-xml": "raw XML"}
MODEL_NAMES = {"claude-opus-5-5": "Claude Opus 5.5", "claude-haiku-5-5": "Claude Haiku 5.5"}
METRICS = (("cost", "cost per run (USD, API rates)"), ("output", "output tokens per run"),
           ("minutes", "minutes per run"))
# Each method's color, the first three categorical slots, light then
# dark: checked for color vision deficiency and contrast in both modes.
COLORS = {"pikslide": ("#257de0", "#338ced"), "python-pptx": ("#f47230", "#e76624"),
          "raw-xml": ("#00b894", "#00a888")}
FONT = 'system-ui, -apple-system, "Segoe UI", sans-serif'

WIDTH, MARGIN = 900, 16
HEADER = 92        # title, subtitle, legend
ROW_HEAD = 30      # a model's name
PANEL_HEAD = 22    # a metric's name
PLOT = 170         # the bars' height at most
NAMES_BAND = 26    # the methods' names under the bars
ROW_GAP = 18
AXIS = 46          # tick labels left of a plot
BAR = 24


def style() -> str:
    light = {"bg": "#ffffff", "ink": "#191919", "ink2": "#666666", "grid": "#e7e7e7", "axis": "#c2c2c2"}
    dark = {"bg": "#191919", "ink": "#efefef", "ink2": "#9c9c9c", "grid": "#303030", "axis": "#474747"}

    def rules(colors: dict, method_colors: dict) -> str:
        return (f".bg{{fill:{colors['bg']}}} .ink{{fill:{colors['ink']}}} .ink2{{fill:{colors['ink2']}}} "
                f".grid{{stroke:{colors['grid']}}} .axis{{stroke:{colors['axis']}}} "
                f".dot{{fill:{colors['ink']};stroke:{colors['bg']}}} "
                + " ".join(f".m-{m}{{fill:{c}}}" for m, c in method_colors.items()))
    return (f"text{{font-family:{FONT}}} "
            + rules(light, {m: c[0] for m, c in COLORS.items()})
            + " @media (prefers-color-scheme: dark){"
            + rules(dark, {m: c[1] for m, c in COLORS.items()}) + "}")


def nice_step(top: float, ticks: int = 4) -> float:
    raw = top / ticks
    power = 10 ** math.floor(math.log10(raw))
    return next(f * power for f in (1, 2, 2.5, 5, 10) if f * power >= raw)


def tick_label(key: str, v: float, step: float) -> str:
    if not v:
        return "0"
    if key == "output":
        return f"{v / 1000:g}K"
    # as many decimals as the step has: 0.025 has three
    decimals = max(0, -Decimal(f"{step:.10g}").normalize().as_tuple().exponent)
    text = f"{v:.{decimals}f}"
    return f"${text}" if key == "cost" else text


def value_label(key: str, v: float) -> str:
    if key == "cost":
        return f"${v:.3f}" if v < 0.1 else f"${v:.2f}"
    if key == "output":
        return f"{v:,.0f}"
    return f"{v:.1f}"


def bar_path(x: float, top: float, base: float, w: float) -> str:
    """A bar rounded 4px at its data end, square at the baseline."""
    r = min(4.0, (base - top) / 2, w / 2)
    return (f"M{x:.1f},{base:.1f} V{top + r:.1f} Q{x:.1f},{top:.1f} {x + r:.1f},{top:.1f} "
            f"H{x + w - r:.1f} Q{x + w:.1f},{top:.1f} {x + w:.1f},{top + r:.1f} V{base:.1f} Z")


def panel(out: list[str], x0: float, y0: float, w: float, key: str, label: str, by_method: dict) -> None:
    out.append(f'<text x="{x0:.1f}" y="{y0 + 14:.1f}" class="ink2" font-size="12">{escape(label)}</text>')
    top_y, base = y0 + PANEL_HEAD + 18, y0 + PANEL_HEAD + 18 + PLOT
    values = [r[key] for rs in by_method.values() for r in rs]
    step = nice_step(max(values) * 1.12)
    ymax = step * math.ceil(max(values) * 1.12 / step)
    scale = lambda v: base - (base - top_y) * v / ymax  # noqa: E731
    left, right = x0 + AXIS, x0 + w - 8
    v = 0.0
    while v <= ymax + step / 2:
        y = scale(v)
        out.append(f'<line x1="{left:.1f}" x2="{right:.1f}" y1="{y:.1f}" y2="{y:.1f}" '
                   f'class="{"axis" if v == 0 else "grid"}" stroke-width="1"/>')
        out.append(f'<text x="{left - 6:.1f}" y="{y + 4:.1f}" class="ink2" font-size="11" text-anchor="end" '
                   f'style="font-variant-numeric:tabular-nums">{tick_label(key, v, step)}</text>')
        v = round(v + step, 10)
    band = (right - left) / len(by_method)
    for i, (m, rs) in enumerate(by_method.items()):
        cx = left + band * (i + 0.5)
        mean = statistics.mean(r[key] for r in rs)
        out.append(f'<path d="{bar_path(cx - BAR / 2, scale(mean), base, BAR)}" class="m-{m}">'
                   f'<title>{NAMES[m]}: mean {value_label(key, mean)}</title></path>')
        runs = sorted(rs, key=lambda r: r["round"])
        for j, r in enumerate(runs):
            dx = (j - (len(runs) - 1) / 2) * 4
            out.append(f'<circle cx="{cx + dx:.1f}" cy="{scale(r[key]):.1f}" r="4" class="dot" stroke-width="4" '
                       f'paint-order="stroke"><title>{NAMES[m]} run {r["round"]}: '
                       f'{value_label(key, r[key])}</title></circle>')
        label_y = min(scale(mean), min(scale(r[key]) for r in rs) - 4) - 6
        out.append(f'<text x="{cx:.1f}" y="{label_y:.1f}" class="ink" font-size="12" text-anchor="middle">'
                   f'{value_label(key, mean)}</text>')
        out.append(f'<text x="{cx:.1f}" y="{base + 17:.1f}" class="ink2" font-size="11" text-anchor="middle">'
                   f'{NAMES[m]}</text>')


def chart(runs: list[dict], task: str) -> str:
    by_model: dict[str, dict[str, list[dict]]] = {}
    for r in sorted(runs, key=lambda r: (model_order(r["model"]), METHODS.index(r["method"]))):
        by_model.setdefault(r["model"], {}).setdefault(r["method"], []).append(r)
    n = {len(rs) for by_method in by_model.values() for rs in by_method.values()}
    runs_said = f"{n.pop()} runs" if len(n) == 1 else "its runs"
    row_h = ROW_HEAD + PANEL_HEAD + 18 + PLOT + NAMES_BAND + ROW_GAP
    height = HEADER + row_h * len(by_model)
    pw = (WIDTH - 2 * MARGIN) / len(METRICS)
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{WIDTH}" height="{height}" '
           f'viewBox="0 0 {WIDTH} {height}" role="img" aria-labelledby="title desc">',
           f'<title id="title">{escape(task)}: what a run took, by model and method</title>',
           '<desc id="desc">' + escape("; ".join(
               f"{MODEL_NAMES.get(model, model)}, {NAMES[m]}: "
               + ", ".join(f"{label.split(' per')[0]} {value_label(k, statistics.mean(r[k] for r in rs))}"
                           for k, label in METRICS)
               for model, by_method in by_model.items() for m, rs in by_method.items())) + '</desc>',
           f"<style>{style()}</style>",
           f'<rect width="{WIDTH}" height="{height}" class="bg"/>',
           f'<text x="{MARGIN}" y="26" class="ink" font-size="16" font-weight="600">'
           f'{escape(task)}: what one run took, by model and method</text>',
           f'<text x="{MARGIN}" y="46" class="ink2" font-size="12">Bar: the mean of {runs_said}; dot: each run. '
           "Each panel has its own scale.</text>"]
    x = MARGIN
    for m in METHODS:
        out.append(f'<rect x="{x}" y="62" width="12" height="12" rx="2" class="m-{m}"/>')
        out.append(f'<text x="{x + 18}" y="72" class="ink" font-size="12">{NAMES[m]}</text>')
        x += 18 + 7.5 * len(NAMES[m]) + 22
    out.append(f'<circle cx="{x + 6}" cy="68" r="4" class="dot" stroke-width="4" paint-order="stroke"/>')
    out.append(f'<text x="{x + 18}" y="72" class="ink" font-size="12">a run</text>')
    for i, (model, by_method) in enumerate(by_model.items()):
        y0 = HEADER + row_h * i
        out.append(f'<text x="{MARGIN}" y="{y0 + 20}" class="ink" font-size="14" font-weight="600">'
                   f'{escape(MODEL_NAMES.get(model, model))}</text>')
        for j, (key, label) in enumerate(METRICS):
            panel(out, MARGIN + pw * j, y0 + ROW_HEAD, pw, key, label, by_method)
    out.append("</svg>")
    return "\n".join(out) + "\n"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--task", default="fizzbuzz", help="the task (default: fizzbuzz)")
    parser.add_argument("-o", "--output", type=Path, default=Path(__file__).resolve().parent / "report.svg",
                        help="the SVG to write (default: bench/report.svg)")
    args = parser.parse_args()
    results = RESULTS / args.task
    runs = [read_run(p) for p in results.glob("*/*/[0-9][0-9]") if (p / "run.json").exists()]
    if not runs:
        raise SystemExit(f"no runs in {results}")
    args.output.write_text(chart(runs, args.task), encoding="utf-8")
    print(f"wrote {args.output}")


if __name__ == "__main__":
    main()
