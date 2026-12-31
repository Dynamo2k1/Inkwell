# ADR 0001: office-core wraps office_oxide, with a mandatory part-list-diff assertion

## Status

Accepted. Implemented in Phase 0 (`office-core`, `office-docx`, `office-xlsx`, `office-pptx`,
`office-mcp`).

## Context

office-rs replaces `office-docs-mcp` (Python, python-docx/python-pptx), which covered 7 tools:
basic paragraph/table text for `.docx` and title+bullets slides for `.pptx`, no Excel at all. The
target is full read/write/edit coverage of `.docx`/`.xlsx`/`.pptx` with a mandatory fidelity
guarantee: never silently drop content on a round trip.

Building OOXML parsing/writing from scratch would duplicate real, substantial prior art.
`office_oxide` (crates.io, MIT/Apache-2.0, v0.1.15, github.com/yfedoseev/office_oxide) is an
actively maintained Rust library reading all six Office formats and writing/editing
`.docx`/`.xlsx`/`.pptx`, backed by a real fidelity-focused test corpus. But it has documented,
open, specific silent-content-loss bugs:

- Embedded OOXML packages in `.docx` silently dropped (issue #304).
- Legacy VML images silently dropped (#268).
- OLE objects in legacy `.doc` completely invisible (#284).
- A piece-table bug losing 84% of `.doc` content with no error (#230).
- `.doc`/`.xls`/`.ppt` metadata never read at all (#244).

Each of these is "save() returns `Ok(())`, but the content is gone" — not a crash, not a
reported error. That failure shape is exactly what office-rs exists to not repeat.

## Decision

`office-core` wraps `office_oxide` for the ordinary happy path (`office_core::opc::ReadHandle`
for reads, `office_core::opc::CreateSession`/`EditSession` for writes/edits), and enforces a
**mandatory part-list-diff assertion on every save**:

1. Snapshot every zip part path (and, for XML parts, byte size + well-formedness) before the
   operation.
2. Perform the office_oxide operation.
3. Snapshot the result the same way, via an independent raw-zip read with no office_oxide
   involvement (`office_core::diff::snapshot`) — it must not share office_oxide's own blind
   spots, since it exists to catch office_oxide's bugs.
4. Assert every part present before is still present after, unless explicitly marked removed
   (`office_core::diff::assert_no_part_loss`).
5. As a secondary, weaker check, assert no still-present part shrank to zero bytes or lost
   well-formed-XML status (`office_core::diff::assert_no_suspicious_shrinkage`).

This does not fix office_oxide's bugs. It converts every one of them from *silent* data loss
into a *loud, immediate* save-time error (`OfficeCoreError::PartLoss` /
`OfficeCoreError::SuspiciousPartChange`) — already a strict improvement over both office_oxide
alone and over python-docx/openpyxl today, neither of which has this discipline.

`office-docx`/`office-xlsx`/`office-pptx` depend only on `office-core`'s `opc` module, never on
`office_oxide` types directly in their own public signatures where avoidable, so the underlying
engine can be swapped later without reshaping their callers. (In practice `office_oxide`'s own
IR/format-specific types — `DocumentIR`, `CellValue`, `ImageFormat` — do appear in office-core's
and the format crates' public APIs, since re-wrapping every one of them would be a large surface
for no fidelity benefit; the boundary that matters is "never call `office_oxide::docx::write`
etc. directly outside `office-core`'s `opc` module," which holds.)

## Known, stated-plainly gap

The part-list diff only catches a part **vanishing**. If office_oxide silently truncates content
*inside* a part it still writes — e.g. dropping paragraphs from `document.xml` while still
emitting a valid, present `document.xml` (exactly issue #230's pattern: 84% content loss, no
error) — the part-list diff alone sees nothing wrong, because the part name is still there.

The secondary check (`assert_no_suspicious_shrinkage`) catches the grossest form of this: a part
shrinking to zero bytes, or XML that was well-formed becoming non-well-formed. It does **not**
prove fidelity was preserved — a part can be legitimately, correctly rewritten with real,
different content, and this check says nothing meaningful about that case. It exists only to
catch gross truncation matching the #230 failure shape, not to replace semantic diffing.

A real fix for the general case would require a semantic diff against the IR (counting
paragraphs/runs/table cells before and after an edit that should not have removed them) — not
built in Phase 0. If a future fidelity regression surfaces that this gap would have caught, that
is the trigger to build it, not a surprise.

## Structural edits patch the package (revised December 2026)

`office_oxide`'s edit types only replace text; they cannot insert paragraphs, tables, images or
slides, and its `EditablePackage` cannot add relationships or content types. Phase 0 worked around
this by rebuilding the file from the IR. That silently dropped headings, bullets, images, themes,
numbering and settings, and because a rebuild counted as a new file, the save check never ran.

Structural docx and pptx edits now go through `office_core::package::Package`:

- Untouched parts are copied still compressed, so they are identical by construction, including
  parts nothing here understands.
- `office_core::xml::Tree` records where each element sits in the source, so new markup is spliced
  into the original XML rather than re-serialising it.
- The saved file is re-read before it goes into place: untouched parts must match the original's compressed bytes, edited parts must hold exactly what was intended and be well-formed.
- Reads are capped, and so are element and namespace counts, because files may be hostile.

Rejected: extending the rebuild to more element kinds. It would always lag behind what real files
contain, and would fail silently each time.

## xlsx cell writes patch the package too (December 2026)

`office_oxide`'s `EditableXlsx::set_cell` replaced a cell's markup without looking at what depended
on it. Overwriting the first cell of a shared formula left every other cell of that formula with
none, and the call still reported success. It also left the calculation chain listing cells that no
longer had formulas, which Excel reports as damage.

`office_xlsx::write_cells` now splices cells into the sheet itself. Cells that shared an overwritten
formula get their own copy of it, the calculation chain is dropped (Excel rebuilds it), and the
workbook is marked for recalculation. Writes that can't be made safely are refused by name.

Adding sheets, formatting and freeze panes on an existing file are not built yet. `office_oxide`
v0.1.15 can't write freeze panes even in a new workbook.

## Consequences

- Every save path in office-rs is provably no-worse than silent — a part-list-diff failure is a
  hard error surfaced to the MCP caller, never swallowed.
- The MCP tool surface is honest about what it can and cannot do per format, rather than
  advertising operations that silently no-op (see `office-mcp/src/main.rs`'s module doc for the
  three tools from the original plan's table that do not exist, and why).
- Later features build on `office_core::package` and `diff` without changing this guarantee.
  Embedded packages, VML images and OLE objects need no special handling in structural edits,
  because untouched parts are always copied as they are.
