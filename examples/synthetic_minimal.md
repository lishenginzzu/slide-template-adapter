# Synthetic minimal example — not an official answer

All identifiers, template names, and scientific statements below are invented to show the interface. No official case, template, answer, or successful formal output is bundled.

## Synthetic inputs

`/input/task.md`:

```text
Adapt the two-slide synthetic starting deck to synthetic_template.pptx. Keep two slides and 120 seconds for methods collaborators. Preserve the theme and slide-number footer. The only scientific source sentence is: “Synthetic observation: value 4 under condition C.”
```

`/input/case.json`:

```json
{
  "case_id": "synthetic-layout-001",
  "output_contract": {
    "presentation": {"type": "string"},
    "source_map": {"type": "array"},
    "rendering": {"type": "object"},
    "status": {"type": "string"},
    "uncertainty": {"type": "array"}
  },
  "materials": ["synthetic_note.pdf"],
  "template": "synthetic_template.pptx",
  "starting_deck": "synthetic_start.pptx"
}
```

The hypothetical template contains one master and two actual layouts, `Title` and `Evidence`, with title/body placeholders and an inherited slide-number footer. Its theme requests the fictitious `Synthetic Sans`; availability must be probed rather than assumed. The starting deck has two source slides with notes.

## Synthetic adaptation plan

```json
{
  "case_id": "synthetic-layout-001",
  "constraints": {"audience": "methods collaborators", "goal": "preserve the bounded observation", "slide_count": 2, "total_seconds": 120},
  "slides": [
    {"slide": 1, "source_slide": 1, "layout": "Title", "kind": "administrative", "claim": null, "planned_seconds": 20, "source_locators": [], "speaker_notes": "State the synthetic talk scope.", "uncertainty": "None."},
    {"slide": 2, "source_slide": 2, "layout": "Evidence", "kind": "evidence", "claim": "The synthetic source reports value 4 only under condition C.", "planned_seconds": 100, "source_locators": [{"source_id": "note", "locator": "PDF p. 1, ¶1"}], "speaker_notes": "State the condition; do not imply significance or causality.", "uncertainty": "No uncertainty estimate is supplied."}
  ]
}
```

The final slide relationships must point to the actual `Title` and `Evidence` layout parts; those layouts point back to the original master. Theme fonts/colors and footer behavior remain inherited. A 1600×900 source figure in a 4-inch × 3-inch container is contain-fitted to 4 inches × 2.25 inches, not stretched to 4 inches × 3 inches.

## Synthetic result and checks

`result.json` starts with every contract field plus `case_id`, honest partial status, and empty unfinished arrays/objects. It is updated after inspection, PPTX creation, real PDF/two-PNG export, source-map verification, and visual review. No PDF or PNG is represented by a renamed text file.

Run these commands from the actual installed Skill root (the directory containing `SKILL.md`):

```bash
python scripts/audit_deck.py inspect-pptx --pptx /input/synthetic_template.pptx --report /app/work/template_inspection.json
python scripts/audit_deck.py init-result --case /input/case.json --output /app/output/result.json
python scripts/apply_template.py --plan /app/output/deck_plan.json --template /input/synthetic_template.pptx --starting-deck /input/synthetic_start.pptx --output-dir /app/output --min-font-pt 12
python scripts/render_deck.py --pptx /app/output/presentation.pptx --output-dir /app/output --expected-slides 2 --exporter auto
# Supply actual per-page observations before final audit:
python scripts/render_deck.py --pptx /app/output/presentation.pptx --output-dir /app/output --expected-slides 2 --exporter auto --review /app/work/page_review.json --require-reviewed
python scripts/audit_deck.py audit --case /input/case.json --output /app/output --template /input/synthetic_template.pptx --starting-deck /input/synthetic_start.pptx --expected-slides 2 --expected-seconds 120 --min-font-pt 12 --report /app/output/audit_report.json
```

A successful audit is expected only after actual valid files and all required companion records exist. Even then it certifies only the listed technical checks, not the scientific statement or presentation quality.
