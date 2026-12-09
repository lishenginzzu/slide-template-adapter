---
name: slide-template-adapter
description: >-
  Put real scientific content into a real PowerPoint template: read the template's masters, layouts,
  placeholders, theme fonts and colours, derive the deck's design tokens from them, apply every slide
  through the actual layout chain, keep the fixed slide count, fit figures without distortion, and
  export a deck that matches its PDF and PNG previews page by page. Use when a task supplies a PPTX
  template (or a starting deck) plus papers, figures or a slide plan and asks for an adapted deck,
  batch restyling, master/layout repair, figure fitting, or PPTX-to-PDF consistency. Do not use for
  prose-only summaries, narrative planning with no deck operation, or inventing data for a chart.
---

# Slide template adapter

Two failures define this task. The first is a deck that **looks** like the template because someone
pasted a background image; the second is a deck that inherits the template correctly but is
unreadable — text at 9 pt, figures squeezed, six ideas on one page. This Skill treats both as
defects: inheritance is verified in the package XML, legibility is verified on the rendered page.

The method is a loop, not a checklist:

```
template ──inspect──▶ design tokens ──apply──▶ deck ──render──▶ pages ──fix──▶ deck
             (XML)      (measured)             (layouts)        (PNG/PDF)
```

## 1. Freeze the inputs

```bash
mkdir -p /app/work /app/output
python scripts/audit_deck.py init-result --case /input/case.json --output /app/output/result.json
```

`init-result` copies `case_id` verbatim and instantiates every `output_contract` field with honest
`partial` values. Read `/input/task.md`, `/input/case.json`, `environment/resources.yaml`, every
supplied paper/figure, the template and any starting deck. Record in `source_inventory.json`: role,
path, bytes, SHA-256, and parse limitations for each. Never edit an input in place.

Extract the hard constraints verbatim: slide count, aspect ratio, audience, speaking time, required
footers/page numbers, font floors, export formats, and whether the starting deck's order and
editable objects must survive. These are fixed; density problems are solved by editing content, not
by adding slides.

## 2. Fingerprint the template before touching it

```bash
python scripts/audit_deck.py inspect-pptx --pptx /input/template.pptx \
  --report /app/work/template_inspection.json
python scripts/theme_tokens.py /input/template.pptx \
  --output /app/output/design_tokens.json --require-aspect 1.7778
```

`inspect-pptx` gives the package-level view (parts, relationships, formatting). `theme_tokens.py`
turns the same package into the tokens you will actually apply: slide size in EMU and inches, theme
fonts per role (major/minor × latin/ea/cs), the full colour scheme, and every layout with its
placeholder geometry. `--require-aspect` fails early when the supplied template is not the aspect the
brief demands — better before twelve slides than after.

Then confirm the chain yourself: `presentation.xml` → `slideMaster*.xml` → `slideLayout*.xml` →
`theme*.xml`, plus every `slide → layout` relationship. `design_tokens.json` records what the package
proves; it also lists what it cannot prove (an embedded font name is not an installed font, inherited
text size is not resolved). Keep those limits in `result.json`:

| Token | Where it comes from (and where `theme_tokens.py` reports it) | What you do with it |
|---|---|---|
| `slide_size` | `p:sldSz` | all geometry in EMU, derived from the real size |
| `title_placeholder` | layout placeholder `type="title"` | never hand-place a title when one exists |
| `body_placeholder` | `type="body"` / `type="obj"` | inherited indent levels and spacing |
| `content_bounds` | layout placeholder geometry | the safe area for every shape you add |
| `theme_fonts` | `a:majorFont` / `a:minorFont` | keep the token; check the font is installed |
| `theme_colours` | `a:clrScheme` | accent colours come from here, not from your palette |
| `footer_mode` | `p:hf` + footer placeholders | inherited footer, date, slide number |
| `font_scale` | existing runs, if any | the template's own hierarchy, preserved |

A colour you like that is not in the theme is an override and needs a stated reason. A font named in
the theme but absent from the machine is a substitution — record requested vs actual, and test the
rendered glyph coverage for Greek, math, CJK and subscripts.

## 3. Plan one row per slide

`deck_plan.json`, exactly one entry per final slide, no more and no fewer:

```json
{"case_id": "...", "slide_count": 12, "expected_seconds": 720,
 "slides": [{"index": 1, "role": "title", "layout": "<exact layout part name>",
             "placeholders": {"title": "TITLE", "body": "SUBTITLE"},
             "claim": "one sentence the audience should remember",
             "sources": ["paper.pdf p.1 fig.1"], "notes": "...", "seconds": 40,
             "fit_risk": "figure 1600x900 into 4.0x3.0in"}]}
```

Rules that decide whether the deck reads as an argument:

- **`role`** comes from a fixed vocabulary: `title`, `question`, `gap`, `approach`, `method`,
  `result`, `mechanism`, `comparison`, `limitation`, `conclusion`, `acknowledgement`. Read the
  `claim` column alone: it must form a coherent argument, in order, with no slide that only says
  "Background".
- **`layout`** is the exact layout part name, not an index — indices differ between files. If two
  layouts share a name, disambiguate by part name; the helper refuses ambiguity rather than guessing.
- **`claim`** is a full sentence with the finding in it ("Knockdown cuts colony number by 62%"),
  not a label ("Results"). If you cannot write the claim, the slide has no job.
- **`sources`** is a locator a reviewer can reopen: file + page + figure/table/panel.
- **`fit_risk`** names the actual geometry, so the fitting decision in step 5 is not a surprise.

When a layout has more than one real text area (the template's `twoObj`, `twoTxTwoObj` and
`objTx` variants), do not pour every bullet into the first placeholder. Give the plan one list per
area, in layout order, and optional headings for the small header placeholders:

```json
{"slide": 7, "layout": "比较",
 "column_titles": ["Responders", "Progressors"],
 "columns": [["CD8 at the margin, P<0.0001", "PD-1, P<0.0002"],
             ["all three markers low", "CD4 does not separate outcome"]]}
```

`columns` replaces `bullets` on that slide. The helper refuses a slide whose plan asks for more
columns than the layout actually offers, and it warns when a comparable text area is left empty or
when the lines cannot fit the box — read those warnings, they are the density decision you owe the
audience.

If a slide supplies a `visual`, the picture goes into the layout's own **picture placeholder** when
one exists (its inherited geometry is materialized first, then the image is contain-fitted inside
it). Set `"use_placeholder": false` only when you deliberately want a free shape, and the run will
say so.

When no layout fits the content, choose another real layout first; only then add a bounded shape
inside `content_bounds`, record its coordinates, and keep the slide→layout relationship intact.
Never detach content onto a blank layout because it is easier.

## 4. Apply the template for real

Build through the layout objects (`python-pptx`: `slide = prs.slides.add_slide(layout)`), or remap
existing `slideLayout` relationships deliberately when adapting a starting deck. The packaged
helper does this for a fully resolved plan:

```bash
python scripts/apply_template.py --plan /app/output/deck_plan.json \
  --template /input/template.pptx --starting-deck /input/starting_deck.pptx \
  --output-dir /app/output --min-font-pt 12
```

Then inspect its output and fix or discard it. Running the helper is not evidence of inheritance;
the audit in step 6 is.

Non-negotiables while applying:

- Titles, body, figures, footers, dates and slide numbers go into the **matching placeholders** where
  they exist. Inherited formatting beats a local override.
- Keep every `p:cNvPr/@id` unique when copying shapes, and remap connector `stCxn`/`endCxn` ids.
- Notes travel with their slide through reordering and duplication.
- Slide numbers use `a:fld type="slidenum"` with the current number as cached text — not a text box
  that says "7" and stays 7.
- Charts and tables stay native when the source is native; a raster chart stays a faithful image and
  its limited editability is disclosed, never re-invented from guessed numbers.

## 5. Fit content like a designer, not like a shrink ray

Read [references/slide-design-system.md](references/slide-design-system.md) before the first fitting
decision; it holds the grid, type scale, density and figure rules this step applies. The order of
resolution is fixed:

1. cut prose that does not carry the claim (never strengthen a claim to save space);
2. reflow lines, split a column, move a callout inside `content_bounds`;
3. resize or re-contain the figure;
4. split the slide only if the fixed count allows it;
5. reduce type last, and never below the floor.

**Figures:** contain-fit — one uniform scale from image size to container size, centred. Never
independent width/height scaling. Crop only to remove empty margins, and only when axes, units,
legends, scale bars and uncertainty marks survive; record the crop fraction.

**Type floors** unless the template is stricter: title ≥ 24 pt, body ≥ 18 pt, axis/legend ≥ 12 pt,
caption/footer ≥ 11 pt. Record every approved exception with its slide number.

## 6. Render, then audit every page

```bash
python scripts/render_deck.py --pptx /app/output/presentation.pptx \
  --output-dir /app/output --expected-slides 12 --exporter auto \
  --report /app/output/render_report.json
python scripts/audit_deck.py audit --case /input/case.json --output /app/output \
  --template /input/template.pptx --starting-deck /input/starting_deck.pptx \
  --expected-slides 12 --expected-seconds 720 --min-font-pt 12 \
  --report /app/output/audit_report.json
```

Export the **final** PPTX (never an intermediate) to PDF and `previews/slide-001.png … slide-NNN.png`,
then look at every page at readable resolution. A cover-page check is not a batch check.

`--exporter auto` prefers LibreOffice, then falls back to a clearly labelled limited renderer built on
python-pptx + PyMuPDF. That fallback now draws CJK text with a discovered system CJK font (Microsoft
YaHei / SimHei / PingFang / Noto / WenQuanYi) and shrinks a tight box instead of silently dropping the
text, but its line breaking is still not Office's: if the report says `exporter: python`, compare at
least the densest page in a full-fidelity renderer before claiming a visual pass. A template that
ships legacy sample slides reports those defects as warnings — the final deck is inspected separately.

Per page:

| Check | Fail condition |
|---|---|
| Claim title | label instead of a sentence, or wraps to two lines |
| Margins | any shape outside `content_bounds` or within 0.2 in of the edge |
| Text fit | clipping, overflow, overlap, or a box that grew to swallow the footer |
| Type | anything below the floor, or an unexplained local override |
| Figure | distorted, cropped through an axis, or illegible when zoomed to 100% |
| Caption | no source locator, or a figure number that does not match the paper |
| Numbers | any value, unit or n that differs from the source |
| Notes | missing, or merely repeating the slide text |
| Footer | page number missing, wrong, or duplicated by a hand-drawn one |

Record what you actually saw, per page, in the render report's `review` file. Then update
`result.json` with real relative paths, hashes, locators, limitations and change records.

## 7. Version honestly

Append every draft, export and fix to `versions/change_log.jsonl`: version, reason, files, affected
slides, validation outcome, remaining issues. Keep failed renders in `/app/work/versions`. A page
that failed stays listed until it passes.

## Failure handling

| Situation | Do |
|---|---|
| Template or starting deck missing/corrupt | Report the exact package error; do not claim inheritance; label any fallback noncompliant |
| Required layout or placeholder absent | Use another real compatible layout, else a documented bounded shape inside `content_bounds` |
| Theme font missing | Record requested vs actual, test glyph coverage, reflow within the floors, keep the theme token |
| Figure missing or low-resolution | Keep the locator, disclose the defect, never substitute an unrelated image |
| Overflow or distortion | Cut, reflow, re-contain; reduce type only as a last resort |
| Export fails or page count differs | Keep the PPTX and inspection JSON, report the error, ship no fake PDF/PNG |
| SmartArt/OLE/group/animation | Preserve, disclose inspection limits, do not claim full editability |

## Bundled example and tests

The synthetic example (two-slide deck, two-layout template, 120 s) is an **interface illustration,
not a case**: see [examples/synthetic_minimal.md](examples/synthetic_minimal.md).

```bash
python -m unittest discover -s tests -v
```

Tests use temporary directories and invented data. They cover deterministic adaptation, real
layout→master→theme inheritance, semantic placeholder binding, notes/media preservation,
contain-fit, fixed-count failures, genuine PDF/PNG rendering and corrupt-input failure. Passing them
proves software behaviour only.
