# Benchmarks

What it takes an LLM, in tokens, to finish a slide three ways: with
pikslide, with python-pptx, and by writing the .pptx's XML by hand, and
whether that holds for a light model as for a strong one: each method is
run by Claude Opus 5.5 and by Claude Haiku 5.5. Each run is a `claude -p`
in a fresh directory outside `$HOME` and this repository, with Claude
Code's own config directory for the benchmark (no CLAUDE.md, settings,
hooks, plugins, skills or memory of yours, and auto memory off), skills
off and only Bash, Read, Write and Edit for tools, given
[tasks/](tasks/)`TASK.md` with [methods/](methods/)`METHOD.md` in it. It
renders with PowerPoint, and ends when the LLM, having looked at its own
PNG, says it's done.

The task, [fizzbuzz](tasks/fizzbuzz.md), is the flowchart of
[tasks/fizzbuzz.pik](tasks/fizzbuzz.pik), its answer, every shape, text
and arrow of it given, so that the runs differ by method, not by what each
LLM decides to draw. A run, set up outside the repository, can't reach the
answer, and one that tries is flagged.

```sh
sh bench/setup.sh                         # $BENCH_HOME: a venv with this pikslide, render-png;
                                          # the first time, it says how to log in for the runs
python3 bench/run.py --check-isolation    # one short run: what a run is given
python3 bench/run.py --runs 1             # fizzbuzz: one run of each model and method
python3 bench/run.py                      # the other four of each
python3 bench/summarize.py > summary.md   # the tables, from each run's run.json
python3 bench/chart.py                    # report.svg, report.md's chart, from the same
python3 bench/check.py                    # each fizzbuzz deck against the task
```

`--task` picks the task, `--model` the models (`claude-opus-5-5
claude-haiku-5-5`), and `--runs N` or `--runs METHOD=N ...` how many runs
of each method. Each round runs every model's methods, the order rotated
from one round to the next. The runs use the Claude subscription logged
in there. A run stops at `--budget` USD at API rates (20) or `--timeout`
minutes (45), and the benchmark stops at an API error (a usage limit,
say) without keeping that run; runs already made are kept. A run's prompt
(`prompt.md`), its statistics (`run.json`: tokens, cost, turns, renders,
minutes, the versions it ran, and anything it shouldn't have done) and
what it made, its program (`.pik`, `make_slide.py`) and the deck, are in
`results/TASK/MODEL/METHOD/NN/`. What Claude Code printed during the run
is read for the statistics, and kept in the run's working directory, as
`stream.jsonl`, not in the results. A run already there is skipped, so
that a later `run.py` makes only the runs still to make; but if one of
them couldn't be compared with a run made now -- its prompt or effort
differs, or it is pikslide's and read another `--help llm` -- the
benchmark stops before it starts and names it, to be removed and made
again. `BENCH_HOME` defaults to `~/.cache/pikslide-bench`, `BENCH_RUNS`,
where the runs work, to `$TMPDIR/pikslide-bench-runs`.

## Checking the slides

For fizzbuzz, `check.py` checks each deck against the task from the
.pptx itself: one slide, the twelve shapes each of its kind and with its
text, four "yes" and four "no" labels, and nothing else on it. What the
deck can't tell is for looking at its picture, which
`render-png DECK.pptx`, in `$BENCH_HOME/bin`, draws: each arrow going
where the task says, the three prints joining, the loop back, no line
crossing a shape or another line, and no text overlapping a line or
running out of its shape.

A run that PowerPoint didn't render for, not answering (`pikslide --png`
then draws the picture itself, and `render-png` stops with an error), is
flagged by `summarize.py`, and is made again.
