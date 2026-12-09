# Whole-deck quality gates

## Canonical artifacts

Use the original `output_contract` paths/names when specified. Otherwise use:

```text
/app/output/
  result.json
  presentation.pptx
  presentation.pdf
  previews/slide-001.png ... slide-NNN.png
  source_inventory.json
  deck_plan.json
  evidence_map.json
  speaker_notes.md
  environment_report.json
  template_inspection.json
  starting_inspection.json        # when a starting deck is required
  final_inspection.json
  render_report.json
  audit_report.json
  versions/change_log.jsonl
```

`deck_plan.json` contains exact `case_id`; fixed `constraints` (`audience`, `goal`, `slide_count`, `total_seconds`, aspect/font/footer requirements); and `slides`. Each slide row contains `slide`, `source_slide` or content IDs, `layout` (template layout name or exact part), `claim`, `kind`, `planned_seconds`, `source_locators`, `speaker_notes`, and `uncertainty`. Administrative pages use `kind: "administrative"`, `claim: null`, empty locators, and strength `not_applicable`; substantive pages need at least one source locator and notes. Contract initialization preserves declared primitive types: integer `0`, number `0.0`, boolean `false`, string `""`, array `[]`, and object `{}` rather than converting all of them to `null`.

`evidence_map.json` contains one `slides` entry per final page. Each entry has `slide`, `kind`, `claim`, `evidence_strength`, `sources` (`source_id` and `locator`), `speaker_notes`, and `uncertainty`. `source_inventory.json` contains `sources` with unique `source_id`, real input `path`, SHA-256, role, and parse limitations. Every scientific claim must remain linked after template adaptation.

`environment_report.json` and `render_report.json` record observed tools/fonts, actual commands, exporter versions, substitutions, unsupported features, and unresolved issues. `render_report.json` also has an ordered `slides` array covering every final page; each entry contains `slide`, `status`, `observations`, and `checks` for `layout`, `bounds`, `fonts`, `colors`, `figures`, `footer`, `notes_sources`, and `export_consistency`. Check values are `pass`, `fail`, `unknown`, or `not_applicable`; unresolved failures/unknowns fail the audit. `versions/change_log.jsonl` appends objects with `version`, `change`, `reason`, `files`, `affected_slides`, and `status`.

## Fit calculations

For image size `(iw, ih)` and container `(cw, ch)`, contain scale is:

```text
scale = min(cw / iw, ch / ih)
display_width = iw * scale
display_height = ih * scale
```

Use one scale for both dimensions and center within the container. A crop may fill the container only if intentional; record `srcRect` or equivalent left/top/right/bottom fractions and recompute the effective source aspect ratio. Axis labels, legends, units, scale bars, and statistical marks are evidence and must remain legible.

For text, calculate from the actual placeholder/box and resolved font size when available. Account for internal margins, line spacing, paragraph spacing, CJK/full-width glyphs, superscripts, and manual line breaks. Automated text-fit estimates are conservative triage only. Resolve clipping by content reduction and reflow before font reduction. Never violate the task's font floor.

## Batch review matrix

For **every** slide, mark pass/fail/unknown and evidence in `render_report.json` for:

1. intended layout and master relationship, placeholder match, and theme continuity;
2. title/body/content bounds, overlaps, clipping, and safe margins;
3. readable font sizes, glyph integrity, and actual substitutions;
4. theme colors/contrast and consistent emphasis;
5. figure aspect ratio, intentional crop, resolution, labels, and figure/source reference;
6. required footer/date/page number with no duplicates or occlusion;
7. correct notes, source locator, claim strength, and uncertainty;
8. matching PPTX/PDF/PNG content and ordering.

Inspect PNGs at a size where small text is readable. Contact sheets help identify global drift but cannot clear page-level readability.

## CLI

Inspect any actual package:

```bash
python scripts/audit_deck.py inspect-pptx --pptx /input/template.pptx --report /app/work/template_inspection.json
```

Initialize or non-destructively fill missing contract fields:

```bash
python scripts/audit_deck.py init-result --case /input/case.json --output /app/output/result.json
```

Optional helper for a fully resolved plan; manual template application remains the default:

```bash
python scripts/apply_template.py --plan /app/output/deck_plan.json --template /input/template.pptx --starting-deck /input/starting_deck.pptx --output-dir /app/output --min-font-pt 12
```

Every slide is added through the named actual template layout. Source title/body placeholders are rebound semantically; other editable shape XML is retained. Related image/chart/embedding parts are cloned into the destination package and relationship IDs remapped. Original notes, plan notes, media, and hyperlinks are preserved where available. Pictures use contain-fit after uniform bounds correction. Required footers/page numbers reuse or clone actual layout placeholders before considering a documented bounded shape.

Export the exact final PPTX and then supply actual page review:

```bash
python scripts/render_deck.py --pptx /app/output/presentation.pptx --output-dir /app/output --expected-slides 12 --exporter auto
python scripts/render_deck.py --pptx /app/output/presentation.pptx --output-dir /app/output --expected-slides 12 --exporter auto --review /app/work/page_review.json --require-reviewed
```

Review JSON has ordered `slides` records. Each contains `slide`, `status`, nonempty page-specific `observations`, and exactly the checks `layout`, `bounds`, `fonts`, `colors`, `figures`, `footer`, `notes_sources`, `export_consistency`, with values `pass`/`fail`/`unknown`/`not_applicable`. No-review export leaves page quality unknown. `--exporter python` is a disclosed limited direct renderer, not Office-fidelity proof.

Audit final delivery:

```bash
python scripts/audit_deck.py audit --case /input/case.json --output /app/output --template /input/template.pptx --starting-deck /input/starting_deck.pptx --expected-slides 12 --expected-seconds 720 --min-font-pt 12 --report /app/output/audit_report.json
```

The inspector returns nonzero for invalid packages or broken required relationships. The auditor additionally fails missing artifacts/contract fields, wrong slide/time counts, absent notes/source maps, unknown/mismatched layouts, unpreserved template layout or master placeholder geometry, changed theme fingerprints, out-of-bounds objects, explicit fonts below the floor, uncropped image aspect distortion, invalid PDF/PNG files, missing/failed page-level review records, and malformed change records. It also checks final PPTX/PDF SHA-256 continuity, actual export operations, plan/evidence/notes consistency, and preservation of starting-slide notes/image media. Pre-existing starting-deck layout defects are warnings when the final deck repairs them; unreadable/corrupt inputs still fail. Text-fit/unknown inheritance and unsupported features remain explicit warnings requiring visual adjudication.

Diagnostics are sorted and JSON is deterministic. Audit failures exit `1`; malformed CLI/input exits `2`. No technical result is a scientific-quality certification.
