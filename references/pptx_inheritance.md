# PPTX inheritance and package inspection

## Relationship model

PPTX is an Open Packaging Conventions ZIP package. Resolve relationships relative to the source part, not relative to the ZIP root. The essential chain is:

```text
ppt/presentation.xml
  → slide master relationship
    → ppt/slideMasters/slideMasterN.xml
      → slide layout relationships
        → ppt/slideLayouts/slideLayoutN.xml
          → owning master relationship
      → theme relationship
        → ppt/theme/themeN.xml
  → ordered slide ID relationships
    → ppt/slides/slideN.xml
      → exactly one owning slide-layout relationship
      → optional notes/media/chart/hyperlink relationships
```

A slide's visible similarity to a layout does not establish this chain. Conversely, an inherited placeholder often has no explicit geometry on the slide; its position comes from the matching layout/master placeholder. Do not mark that missing slide-level geometry as an error.

## Placeholder identity

Match placeholders primarily by `idx` and semantic `type` (`title`, `ctrTitle`, `body`, `pic`, `ftr`, `dt`, `sldNum`, and others), then inspect geometry and prompt text. Layout array indices and filenames are unstable across decks. Title and centered title are not interchangeable without checking semantics. Body placeholder index 1 on one template need not equal index 1 on another.

For every final slide, record:

- slide part and ordered slide number;
- relationship target to layout, layout name/type, and layout-to-master target;
- slide placeholders and their matching layout placeholders;
- effective geometry when explicitly available, with inherited/unknown status otherwise;
- footer/date/slide-number inheritance (`p:hf`) and visible footer-related placeholders;
- notes part and nonempty speaker-note text.

Do not delete a layout/master merely because no current slide uses it; template integrity and future editing may require it. Do not add a new arbitrary master when an existing layout is suitable.

## Theme preservation

Read `a:fontScheme` major/minor fonts (`a:latin`, `a:ea`, `a:cs`) and `a:clrScheme` from the actual theme. Theme tokens such as `+mj-lt`, `+mn-ea`, `accent1`, and `bg1` are meaningful inheritance; replacing them with a guessed RGB/font name can break later theme edits.

Compare final and original template theme fingerprints and master/layout identities. If intentional theme edits are allowed, record old/new values and why. If preservation is required, unexpected differences fail even when the rendered slide looks similar.

Font existence is an environment property. A typeface string in PPTX is a request, not proof of installation. Record font-discovery evidence and exporter substitution, then inspect rendered glyphs. CJK and mathematical glyphs may use different fallback fonts within one text run.

## Safe editing practices

- Duplicate/copy a working package before changing relationships.
- Add slides through actual template layout objects where the library supports it. For direct OPC edits, update `[Content_Types].xml`, `.rels`, presentation slide ID lists, and every dependent part consistently.
- When duplicating slides, copy/remap images, charts, notes, hyperlinks, and other relationships; never leave a relationship targeting nonexistent media.
- Preserve unknown XML parts and unsupported objects when possible. A library that silently drops SmartArt/OLE/animation is not lossless.
- Use native placeholders before adding free text boxes. Custom content shapes are acceptable when documented, bounded, and still attached to the intended layout.
- Keep editable text as text and source figures as separate picture/chart objects. A full-slide raster image is not an acceptable editable adaptation.

## Optional executable adaptation behavior

This describes an optional fallback for a fully resolved plan; manual template application through actual layout objects remains the default.

`scripts/apply_template.py` uses the actual template's layout objects for every output slide. With a starting deck, it transfers title/body `txBody` content into matching semantic destination placeholders, removes stale source placeholder identity from copied non-placeholder content, and retains native text/table/chart/shape XML where the package relationships can be cloned. Raster images become real destination `ImagePart` objects; other related parts are cloned to noncolliding part names, with internal and external `r:id`/`r:embed`/`r:link` references remapped. Internal slide hyperlinks use the plan's source-slide map. Original and planned notes are combined in the destination notes part.

Source-to-destination size changes use uniform scaling and translation; images then use native-pixel/effective-crop contain-fit. A missing layout, broken relationship, unreadable embedded image, wrong fixed count/time, or unavailable `python-pptx` fails honestly. Advanced SmartArt/OLE/animation/chart formatting still needs render inspection; preservation of package parts is not a fidelity guarantee.

## Targeted implementation safeguards

- A layout display name is not necessarily unique. Select an exact layout part when names collide; fail an ambiguous name rather than silently selecting the first layout.
- Copied source shapes can reuse IDs already occupied by destination placeholders. Reassign every copied `p:cNvPr` ID, including IDs nested in groups, and remap `a:stCxn`/`a:endCxn` connector references to the new IDs.
- An extra source placeholder copied as a normal shape may lose inherited geometry. Materialize the source geometry before scaling, and use XML element tags rather than an unsupported post-copy `shape_type` query to identify pictures and groups.
- Page numbers requested as dynamic content use a native `a:fld type="slidenum"` field with deterministic field ID and visible cached page text, not an unrelated static text run.
- The inspector rejects duplicate/invalid shape IDs, placeholder `type + idx` mismatches, and notes parts whose reverse slide relationship points to another slide. These are structural checks, not visual certification.

## What the bundled inspector reports

`inspect-pptx` emits deterministic JSON containing slide size, masters/layouts/themes, ordered slide relationships, placeholders, explicit text sizes/fonts, bounds, notes presence, footer flags, and picture aspect/crop information. It resolves internal targets with normalized POSIX paths and ignores external targets for package inheritance.

It deliberately marks unavailable inherited geometry/font sizes as unknown rather than guessing. It does not calculate exact PowerPoint line breaking or fully evaluate grouped/rotated objects, SmartArt, OLE, animation, or all chart internals. These are warnings for human render review, not silent passes.
