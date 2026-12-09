# Template adaptation patterns

The template is a package of masters, layouts, placeholders, themes, and relationships. Match by semantic role, not layout index.

## Layout mapping table
| Content role | Preferred layout | Required placeholders | Fallback |
|---|---|---|---|
| Title | title slide | title, subtitle | title-only + bounded subtitle |
| Section/roadmap | section header | title | title+content |
| Claim/evidence | title and content | title, body | title-only + bounded body |
| Two-column comparison | two content | title, two bodies | title+content + aligned shapes |
| Figure-first | title and content/picture | title, picture/body | title-only + contained picture |
| Table | title and content | title, table/body | title-only + native table |
| Conclusion | title and content | title, body | title-only + bounded body |

## Adaptation rules
- Add every slide through a real template `slideLayout`; keep layout→master→theme and slide-size/footer inheritance.
- Bind title/body by placeholder type/index and semantic role. Do not paste a template screenshot as background.
- If a needed placeholder is absent, choose another actual layout first; otherwise add a bounded native shape inside the safe area and record it.
- Preserve unknown XML, media relationships, notes, hyperlinks, and embedded parts when editing an existing deck.
- Contain-fit scientific images with uniform scale; crop only for a documented reason and never remove axes/units/legends.
- Apply one font/spacing ladder across the whole deck; body ≥18 pt, titles ≥24 pt, captions ≥12 pt unless the template is stricter.
- Keep footers/page numbers inherited; do not hand-draw a second footer.

## Batch consistency checklist
1. Same title/body geometry and margins on repeated page types.
2. Same font families/sizes by role; no unexplained local overrides.
3. Same figure caption/source-note style and placement.
4. Page numbers/footers present and not duplicated.
5. Every slide uses the intended layout; no slide silently fell back to a blank/default layout.
6. Final PPTX and PDF/PNG renders agree page by page.

## Final check
- Template/master/layout/theme chain is inspectable for every slide.
- Source content, numbers, figure numbers, and notes survive the adaptation.
- No overflow, distortion, missing media, or unavailable-font claim.
- A reviewer can rerun the plan and reproduce the same deck and export.
