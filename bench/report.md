# What a slide costs an LLM: pikslide, python-pptx and hand-written XML

## Introduction

Drawing a diagram for a slide is two jobs. One is saying what it means:
the steps, the decisions, what leads to what. The other is the design:
where each shape goes, how the lines bend round the others, what lines
up with what. By hand, the second takes most of the time.

With an LLM, the two can be split. A person says what the diagram means,
in natural language, and leaves the design to the LLM. What the LLM
hands back should then be something both can work on: not a picture,
and not a program, but a short text the LLM writes and a person can
read, which turns into a slide of native PowerPoint shapes.

Ask an LLM for a slide, though, and it makes the `.pptx` itself. A
`.pptx` is a zip of XML parts, and the LLM writes them: by hand, every
shape's position in the slide's XML, or, with a library such as
python-pptx, through a Python program that writes them for it. Either
way the LLM works out where everything goes, in coordinates, and what it
hands back is the deck, or a program.

pikslide is the text. A `.pik` places shapes one after another and
relative to one another, with no coordinates to work out, and pikslide
renders it into editable shapes in the deck's theme.

What does each cost the LLM, and does the answer hold for a light model
as for a strong one? Claude Opus 5.5 and Claude Haiku 5.5, in Claude
Code, each drew the same flowchart three ways, five times each, each
time until it had looked at its own rendering and judged it done:

| per run, mean ± sd (n = 5) | pikslide | python-pptx | raw XML |
|---|---:|---:|---:|
| **Claude Opus 5.5** | | | |
| cost, at API rates | **$0.28** ± 0.05 | $0.60 ± 0.09 | $1.53 ± 0.13 |
| output tokens | **4,879** ± 1,286 | 16,731 ± 3,567 | 48,463 ± 4,015 |
| minutes | **0.9** ± 0.3 | 2.9 ± 0.6 | 6.6 ± 0.6 |
| turns | **8.6** ± 0.9 | 16.0 ± 3.4 | 26.6 ± 1.3 |
| renders | **1.2** ± 0.4 | 3.0 ± 0.7 | 2.0 ± 0.0 |
| **Claude Haiku 5.5** | | | |
| cost, at API rates | **$0.023** ± 0.004 | $0.038 ± 0.008 | $0.066 ± 0.013 |
| output tokens | **25,209** ± 2,497 | 46,706 ± 10,580 | 77,828 ± 8,829 |
| minutes | **2.1** ± 0.2 | 3.7 ± 0.5 | 5.1 ± 0.5 |
| turns | **11.0** ± 3.2 | **11.0** ± 4.2 | 22.4 ± 1.5 |
| renders | **1.2** ± 0.4 | 2.8 ± 0.8 | 2.4 ± 0.5 |
| **what it wrote**, either model | **1.5–1.9 KB**: 42–54 lines of `.pik` | 7.4–14.6 KB: 213–381 lines of Python | 29.5–37.9 KB: 11–16 XML parts |

![For each model, the cost, output tokens and minutes of a run, by method: each method's mean as a bar, each run as a dot](report.svg)

- **Against having the LLM write the `.pptx` itself**, the first thing
  one would try, pikslide with Opus costs under a fifth as much, writes
  a tenth of the output, and is done in under a seventh of the time, in
  a third of the turns. With Haiku it costs a third as much, writes a
  third of the output, and takes under half the time and half the
  turns.
- **Against python-pptx**, the closer of the two, pikslide with Opus
  costs 53% less, writes 71% less output, takes 70% less time and 46%
  fewer turns, and renders 1.2 times where python-pptx renders 3. With
  Haiku it costs 40% less, writes 46% less output and takes 42% less
  time, in as many turns, and renders 1.2 times to 2.8.
- **A light model narrows the gap, but doesn't close it.** Haiku thinks
  at length whatever it draws with, so a method's share of what it
  writes is smaller (see *Thinking*, below). What doesn't shrink is
  what pikslide spares it: the layout code, and the coordinates.
- **The cheapest slide is Haiku's with pikslide**: $0.023 a run, a
  twelfth of Opus with pikslide and a twenty-sixth of Opus with
  python-pptx, and all five as the task says, from the same
  reference that Opus reads.

On each of these, the five runs of one method don't overlap the five of
another, but for these: with Haiku, pikslide's and python-pptx's costs
($0.020–0.030 against $0.028–0.047) and turns (8–16 against 7–17)
overlap; and renders, with either model, meet at two. All thirty slides
are as the task says.

## The task

[tasks/fizzbuzz.md](tasks/fizzbuzz.md), a flowchart of FizzBuzz whose
every shape, text and arrow the task gives: ovals `Start` and `End`,
rectangles `i = 1` and `i = i + 1`, four diamonds, four parallelograms,
and thirteen arrows with their labels, the three `print`s joining into
one line down the right and a loop back round the left. Arrows end on
outlines, no line crosses a shape or another line, and no text overlaps
a line or runs out of its shape. Nothing else goes on the slide.

A task this fully specified leaves the LLM nothing to decide about what
the diagram says, only how to draw it, so runs differ by method rather
than by what each chose to draw. Its bent and joining lines are where
placing shapes by coordinates is hardest.

The method paragraph that goes into the task ([methods/](methods/)):

- pikslide: *write fizzbuzz.pik and render it with
  `pikslide fizzbuzz.pik fizzbuzz.pptx --png` … Start with
  `pikslide --help llm`, the language reference in one text.*
- python-pptx: *write make_slide.py, a Python script that uses
  python-pptx (installed) … Render the slide with `render-png`.*
- raw XML: *build fizzbuzz.pptx by hand, with no Python or other program
  generating it: write each part of the package … and zip the parts …*

Each ends: *Look at the PNG yourself before you finish, and fix anything
above it doesn't meet, then render again.*

## How it was measured

- **The run.** `claude -p` (Claude Code 2.1.346), models
  `claude-opus-5-5` and `claude-haiku-5-5`, effort `xhigh` for both,
  logged in with a Claude subscription, with pikslide 0.11.1 as it is
  on `main` after #101, whose `--help llm` is 16 KB. Each run starts in
  a new directory outside `$HOME` and this repository, with a Claude
  Code config directory of its own: no CLAUDE.md, settings, hooks or
  memory, auto memory off, skills off, no MCP servers, and only the
  Bash, Read, Write and Edit tools. The raw XML runs may not run Python,
  Node, Perl, Ruby or uv. All three render with PowerPoint
  (`pikslide --png`, or `render-png`, which calls the same code).
- **Done** is when the LLM, having looked at its PNG, says so; every run
  got there, none hit the 45-minute or $20 cap. Rounds 2 and 3, of
  every model and method, were made again: the first time, other
  applications had been busy on the machine, which shows in the
  minutes.
- **Tokens** are Claude Code's own count for the run: input, cache writes,
  cache reads and output, thinking included. Their total is dominated by
  cache reads, each turn reading the conversation so far again, so it
  overstates what the reading costs. Claude Code also counts the
  thinking apart; `run.json` doesn't keep that, but the output the
  runs printed does, for rounds 2 to 5, and *Thinking* below is from
  those twenty-four runs.
- **Cost** is Claude Code's `total_cost_usd` at the models' API list
  rates, which reproduce every run's figure. Per million tokens, Opus
  5.5: $4 input, $8 cache write (one-hour cache), $0.20 cache read and
  $20 output; Haiku 5.5: $0.10, $0.20, $0.01 and $0.50, five times that
  for a request whose prompt is over 100,000 tokens, as one in each of
  two Haiku raw XML runs was. The runs themselves were on a
  subscription.
- The models and the methods were interleaved, their order rotated each
  round. [run.py](run.py) runs them, [summarize.py](summarize.py)
  tabulates them, [chart.py](chart.py) draws the chart, and each run's
  prompt, statistics (`run.json`), program and deck are in
  `results/fizzbuzz/MODEL/METHOD/NN/`.

## Results

### Claude Opus 5.5

| per run: mean ± sd (min–max) | pikslide | python-pptx | raw XML |
|---|---:|---:|---:|
| cost | **$0.28** ± 0.05 (0.23–0.34) | $0.60 ± 0.09 (0.52–0.74) | $1.53 ± 0.13 (1.32–1.67) |
| output tokens | **4,879** ± 1,286 (3,873–6,697) | 16,731 ± 3,567 (14,159–22,922) | 48,463 ± 4,015 (42,202–53,111) |
| cache writes | 19,747 ± 2,233 (17,037–22,395) | 27,976 ± 2,596 (24,219–30,953) | 58,676 ± 4,955 (50,580–64,138) |
| cache reads | 115,444 ± 26,762 (95,259–155,441) | 193,041 ± 32,697 (143,533–218,677) | 446,314 ± 59,585 (367,002–515,678) |
| all tokens | 140,085 ± 30,088 (118,206–184,551) | 237,767 ± 36,751 (182,742–271,428) | 553,474 ± 64,981 (459,806–623,140) |
| turns | **8.6** ± 0.9 (8–10) | 16.0 ± 3.4 (11–19) | 26.6 ± 1.3 (25–28) |
| renders | **1.2** ± 0.4 (1–2) | 3.0 ± 0.7 (2–4) | 2.0 ± 0.0 (2–2) |
| minutes | **0.9** ± 0.3 (0.7–1.3) | 2.9 ± 0.6 (2.3–3.8) | 6.6 ± 0.6 (5.8–7.4) |

### Claude Haiku 5.5

| per run: mean ± sd (min–max) | pikslide | python-pptx | raw XML |
|---|---:|---:|---:|
| cost | **$0.023** ± 0.004 (0.020–0.030) | $0.038 ± 0.008 (0.028–0.047) | $0.066 ± 0.013 (0.051–0.079) |
| output tokens | **25,209** ± 2,497 (23,203–29,464) | 46,706 ± 10,580 (35,258–57,460) | 77,828 ± 8,829 (65,611–86,718) |
| cache writes | 38,699 ± 4,584 (34,852–46,543) | 57,297 ± 10,134 (42,594–67,374) | 86,601 ± 9,665 (73,051–95,866) |
| cache reads | 275,015 ± 157,013 (185,944–553,903) | 341,839 ± 168,235 (178,524–618,193) | 478,766 ± 99,718 (329,355–601,163) |
| all tokens | 338,944 ± 163,972 (244,015–629,942) | 445,860 ± 179,721 (256,388–740,209) | 643,213 ± 116,618 (468,031–779,454) |
| turns | **11.0** ± 3.2 (8–16) | **11.0** ± 4.2 (7–17) | 22.4 ± 1.5 (20–24) |
| renders | **1.2** ± 0.4 (1–2) | 2.8 ± 0.8 (2–4) | 2.4 ± 0.5 (2–3) |
| minutes | **2.1** ± 0.2 (1.9–2.3) | 3.7 ± 0.5 (3.0–4.1) | 5.1 ± 0.5 (4.5–5.5) |

### Where the cost goes

Per run:

| | pikslide | python-pptx | raw XML |
|---|---:|---:|---:|
| **Opus 5.5** | | | |
| output, $20/M | $0.10 | $0.33 | $0.97 |
| cache writes, $8/M | $0.16 | $0.22 | $0.47 |
| cache reads, $0.20/M | $0.02 | $0.04 | $0.09 |
| all | $0.28 | $0.60 | $1.53 |
| **Haiku 5.5** | | | |
| output, $0.50/M | $0.013 | $0.023 | $0.039 |
| cache writes, $0.20/M | $0.008 | $0.012 | $0.017 |
| cache reads, $0.01/M | $0.003 | $0.003 | $0.005 |
| requests over 100,000 tokens | | | $0.004 |
| all | $0.023 | $0.038 | $0.066 |

### Thinking

Of the output, how much is thinking, and how much is what the LLM
wrote: its program, its commands and what it said. Per run, in the
twenty-four runs of rounds 2 to 5:

| output tokens | pikslide | python-pptx | raw XML |
|---|---:|---:|---:|
| Opus 5.5, written | 2,502 | 7,370 | 25,443 |
| Haiku 5.5, written | 2,847 | 7,241 | 22,226 |
| Opus 5.5, thinking | 2,570 | 9,406 | 21,857 |
| Haiku 5.5, thinking | 22,753 | 42,327 | 55,013 |

The two models write about as much as each other with each method: the
method decides it. Thinking is where they part. Opus thinks about as
much as it writes; Haiku thinks most of its output, 89% of it with
pikslide, nine times as much as Opus there. And Haiku's thinking
depends less on the method: python-pptx makes it think 1.9 times as
much as pikslide does, where it makes Opus think 3.7 times as much. So
the ratios between the methods shrink with Haiku: python-pptx writes
2.5 to 3 times what pikslide writes, with either model, but its whole
output is 3.4 times pikslide's with Opus, and 1.9 times with Haiku.

### What makes the difference

- **Writing the `.pptx` by hand costs the most of everything.** A raw
  XML run writes the whole package: content types, relationships,
  presentation, slide master, layout, theme and the slide, 11 to 16
  parts, about 19 to 25 KB of XML for the slide alone, every shape's
  position and every bend of every line in coordinates. With Opus that
  is $0.97 of output, and 27 turns whose conversation grows with all it
  has written, read again each turn.
- **python-pptx writes the package, but the LLM still places every
  shape.** Every python-pptx run, with either model, wrote a small
  layout engine before it drew anything: 6 to 19 functions of its own to
  find a shape's sides, draw a line or a path of segments, and put a
  label beside a line or above it, one of them even a check of its own
  geometry (381 lines). Only then could it place each shape.
- **pikslide is that engine already**, so a `.pik` says only what goes
  where, relative to what:

  ```
  End: oval "End" fit with .w at 1in right of Check.e
  arrow "no" above from Check.e to End.w
  ```

  It is a fifth the length of the python-pptx script and a twentieth of
  the hand-written XML. Output is where pikslide saves most: with Opus,
  $0.24 of the $0.32 between it and python-pptx.
- **About one render.** Eight of the ten pikslide runs rendered once and
  were done. The reference tells the LLM to check a diagram with
  `--check`, which prints where every object went, and any overlap, as
  JSON, without a picture to make and read. The python-pptx and raw XML
  runs rendered two to four times, looking at a PNG each time to see
  what they had drawn.
- **What pikslide pays is the reference**, `pikslide --help llm` (16 KB),
  read once a run and cached. With Opus its cache writes are 29% below
  python-pptx's, which reads no reference but puts its longer script and
  its extra renders into the conversation instead.
- **Not told apart from python-pptx in five runs:** all tokens, with
  either model, and, with Haiku, cost and turns. All tokens are mostly
  cache reads, the conversation read again each turn, and their ranges
  overlap: pikslide's means are lower, but five runs can't say that
  they are.

### Since pikslide 0.7.0

The previous runs, with Opus 5.5 and pikslide 0.7.0, read a 24.5 KB
`--help llm`; this one reads 16 KB, laid out for an LLM alone (#101).
pikslide's runs went from $0.34 to $0.28, from 6,556 output tokens to
4,879, from 22,875 cache writes to 19,747, and from 1.3 minutes to 0.9.
Claude Code is a newer one too (2.1.330, now 2.1.346), and the other
two methods, whose prompts didn't change, moved as well, python-pptx
from $0.54 to $0.60 and raw XML from $1.66 to $1.53: not every part of
pikslide's change is the reference's, and these runs can't say how
much is.

### What the runs did besides

- Opus, in two pikslide runs, passed `--check`'s JSON through Python to
  pick out what it wanted, and in one took the `.pptx` apart to read the
  slide's size, where the reference says to check with `--check`, not by
  unzipping.
- Haiku, in three of its runs, asked `render-png` for `--help`, which it
  then took for a deck; `render-png` now answers it. In one pikslide
  run, Haiku cropped the lines' joins and ends from its PNG and
  enlarged them with Pillow, to look closer before it said it was done
  (16 turns, its most).

### Quality

All thirty slides are as the task says. [check.py](check.py) read every
deck: one slide, the twelve shapes each of its kind and with its text,
four "yes" and four "no" labels, and nothing else on it, no other text,
placeholder or notes. Every PNG, rendered again from its deck with
PowerPoint and looked at, has each arrow where the task says, the three
prints joining one line into `i = i + 1` and the loop going back round
the left, with no line crossing a shape or another line, and no text
overlapping a line. The PNGs aren't kept; `render-png` draws one again
from a run's deck. pikslide drew `Start` and `End` as pills, as its
`oval` is; the other runs drew ellipses. No method, and no model,
bought its cost with a worse slide.

## Discussion: beyond the benchmark

The benchmark counts one diagram, drawn once. A diagram outlives that:
it is changed, kept, reused. There, what pikslide gives is not in the
figures above.

- **Editing without an LLM costs no tokens.** The `.pik` is the diagram,
  in some fifty lines a person can read. A label, a color or a new step
  is a line or two to change, and the rest follows, since each shape is
  placed by the ones before it. Adding a step after `i = 1` to a run's
  `.pik` took two lines; every shape below it moved down, the prints'
  line and the loop followed, and `--check` found nothing wrong.
  pikslide writes the deck again in under a second, PowerPoint's
  picture of it aside. Changing a python-pptx slide means changing a
  Python program of 213 lines or more, and knowing python-pptx;
  changing a hand-written one, 19 KB or more of slide XML.
- **Editing with an LLM costs little.** Asked for a change, the LLM
  reads and rewrites a `.pik` a fifth the size of the script, a
  twentieth of the XML, and changes the lines it is about, not the
  coordinates below them.
- **Editing in PowerPoint, and back.** The deck is native shapes, each
  named after its label in the `.pik` (`Start`, `Init`, `Check`, …),
  where half the python-pptx decks left PowerPoint's own names
  (`Oval 1`, `Rectangle 2`, …). A person can finish the slide in
  PowerPoint, and an LLM given the edited deck can match each shape to
  its line and carry the edits into the `.pik`.
- **Reproducible.** The same `.pik` renders the same deck. A run's
  `.pik`, rendered again, wrote every part of the `.pptx` byte for byte
  as the run had; only the zip's file times differ. The `.pik` is what
  to keep, in git, and what a diff shows. (With the same pikslide and
  fonts: `fit` measures text in the fonts installed.)
- **A diagram is text.** It can be pasted into a chat, an issue, a review
  or a Markdown file, and taken apart and put together: a block,
  `[ … ]`, goes from one diagram into another with its names.
- **Templates, as macros and as decks.** `define` makes a house shape a
  word (`define card { box $1 fill accent1 fit }`), and `include` shares
  such definitions between diagrams; pikslide ships `figures.pik`,
  macros for cycles, chevrons, pyramids, funnels, Venn diagrams, a
  matrix and hubs. `--template` draws in a company deck's theme, its
  colors and fonts, which the shapes keep linked: the diagram recolors
  with the deck.

## Caveats

- One task, two models, one effort setting, five runs of each model and
  method. Runs vary: with Opus, pikslide's cost from $0.23 to $0.34,
  python-pptx's from $0.52 to $0.74, raw XML's from $1.32 to $1.67; with
  Haiku, $0.020 to $0.030, $0.028 to $0.047 and $0.051 to $0.079.
- The minutes include PowerPoint's renders, which take longer when
  PowerPoint has to start, and the time the API takes to answer, which
  the machine doesn't decide. Rounds 2 and 3 were made again for that
  reason; the tokens, cost, turns and renders don't depend on it.
- What the task doesn't specify is up to the LLM. Nineteen of the twenty
  python-pptx and raw XML runs colored their shapes, and two, both
  Opus's, set the shapes' text in a monospace font; no pikslide run
  colored its shapes.
- Cost is at API list rates; the runs were on a subscription.
