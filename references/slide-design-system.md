# Scientific slide design system

Numbers here are defaults for a 16:9 deck (13.333 × 7.5 in). When a template supplies its own
masters, layouts and theme, **the template wins** — measure it and substitute its values. What must
not change is the *ratio* between elements: one title size, one body size, one caption size, one
accent colour, one margin. A deck fails visually when those ratios drift page to page, not when the
absolute numbers differ from this page.

## 1. Canvas and grid

| Element | 16:9 | 4:3 (10 × 7.5 in) |
|---|---|---|
| Side margin | 0.62 in | 0.55 in |
| Top of title | 0.42 in | 0.40 in |
| Title band height | 0.95 in | 0.90 in |
| Body area | 12.09 × 5.35 in | 8.90 × 5.15 in |
| Footer baseline | 7.05 in | 7.05 in |
| Column grid | 12 columns, 0.25 in gutter | 8 columns, 0.25 in gutter |

Everything sits inside the body area. A shape that touches the slide edge reads as a mistake, and a
shape that crosses the footer rule reads as a collision — both are what a reviewer notices first.

## 2. Type scale

| Role | Size | Weight | Colour |
|---|---|---|---|
| Deck title (cover) | 40–44 pt | 700 | `#1B2430` |
| Section divider | 34–40 pt | 700 | `#1B2430` |
| Slide title | 28–32 pt | 700 | `#1B2430` |
| Body | 18–20 pt | 400 | `#1B2430` |
| Secondary / annotation | 14–16 pt | 400 | `#5A6673` |
| Figure caption, source | 11–12 pt | 400 | `#5A6673` |
| Footer, page number | 9–10 pt | 400 | `#8A939E` |

- Body never below **16 pt**; nothing on a slide below **11 pt**.
- Line spacing 1.15–1.25; 8–10 pt space after a paragraph; never double-space to fill a slide.
- One idea per line, ≤ 12 words per bullet, ≤ 6 bullets per slide. Past that it is a figure, a
  table, or two slides.
- Title on one line. If it wraps, the claim is too long — shorten the claim, do not shrink the type.
- Do not use bold for emphasis inside body text more than once per slide; bold loses meaning when it
  is everywhere.

## 3. Colour

- One accent, used only for the element the claim is about. Everything else is neutral.
- Text `#1B2430`, secondary `#5A6673`, rules `#D8DFE6`, background `#FFFFFF`. Pure black on pure
  white is harsh on a projector; `#1B2430` is not.
- Data colour: sequential ramp for magnitude, diverging ramp for signed change, categorical set of
  at most five for identity. Never a rainbow for an ordered variable.
- **Never encode a distinction in colour alone.** Add a label, a shape, a line style or a direct
  annotation. Roughly 8% of a male audience cannot separate your red from your green.
- Accent fill behind text needs ≥ 4.5:1 contrast; large display type needs ≥ 3:1.

## 4. Figures

- One figure per slide, occupying **≥ 55%** of the body area. A smaller figure is decoration; make it
  a table, or put it on its own slide.
- **Contain-fit**: uniform scale, centred, letterboxed. Never stretch width and height independently
  — a distorted axis is a false claim about the data.
- Crop only empty margins, and only when axes, tick labels, units, legends, scale bars, error bars and
  significance marks all survive the crop. Record the crop fraction.
- Redraw a chart from data only when the data exists. A raster chart stays a faithful image, with its
  reduced editability disclosed.
- Caption below the figure, 11–12 pt, and it carries the source: `Fig. 3b, p.7`. A figure without a
  source locator is an assertion without evidence.
- Panel letters (a, b, c) at 14 pt bold, top-left of each panel, in a fixed position across panels.

## 5. Tables

- ≤ 6 rows × 5 columns on a slide. More rows means the table belongs in the appendix.
- Header row: accent tint background, 12 pt semibold. Body 12 pt. Numbers right-aligned, units in the
  header (`n`, `%`, `µM`), never repeated in every cell.
- One decimal more than the source is a lie; one fewer is a rounding decision you must state.
- No vertical rules, no zebra striping heavier than 4% grey.

## 6. Density targets

| Slide kind | Body words | Empty body area |
|---|---|---|
| Claim + 3 bullets | 35–55 | ≥ 35% |
| Figure slide | 15–30 (caption + 1 takeaway) | ≥ 25% |
| Table slide | 20–40 | ≥ 30% |
| Method diagram | 25–45 | ≥ 30% |
| Conclusion | 30–50 | ≥ 40% |

A slide with 90+ body words is a document page. Cut it, or split it if the fixed count allows.

## 7. Page archetypes

| Role | Structure |
|---|---|
| `title` | Deck title, subtitle (one line), authors/affiliation, date. No bullet points. |
| `question` | The research question as one sentence, plus one line of why it matters. |
| `gap` | What is unknown, stated as a gap, not as a literature list. |
| `approach` | One schematic of the design; the audience should read the logic without narration. |
| `method` | Instrument/cohort/analysis in one diagram or one 3-column block. |
| `result` | Claim title + figure + one-line takeaway. The number in the title is in the figure. |
| `mechanism` | Pathway/model diagram with the changed node accented. |
| `comparison` | Two-column contrast or a small table; the winner is visually obvious. |
| `limitation` | Honest, specific, with the direction of the bias. |
| `conclusion` | Three sentences maximum; each maps to a result slide. |

## 8. Notes and delivery

- Speaker notes carry what is *not* on the slide: the transition sentence, the caveat, the number you
  would say aloud. Notes that repeat the slide are noise.
- Budget seconds per slide in the plan and check the sum against the stated talk length. A 12-minute
  talk at 12 slides is 60 s per slide; a slide planned at 8 s has no job.
- The deck must survive being read without the speaker: claim titles plus captions should carry the
  argument.

## 9. Page-level QA gate

Run this on every page, at readable resolution, and record what you saw:

1. Title is a claim, one line, inside the title band.
2. No shape outside the body area; no shape within 0.2 in of the slide edge.
3. No clipped text, no overlapping boxes, no text over a figure's data.
4. Type at or above the floor; every override has a reason.
5. Figure undistorted; axes, units and legends legible at 100%.
6. Caption present, with a source locator that matches the paper.
7. Every number and unit matches the source exactly.
8. Notes exist and add information.
9. Footer and page number present, correct, not duplicated.
10. The page's claim is supported by what is visible on the page.

Anything that fails is fixed or disclosed. A deck is finished when every page passes, not when the
last slide exists.
