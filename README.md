# Inkwell

**Read, create, and edit real Office files — docx, xlsx, pptx — without silently losing content.**

Inkwell is an MCP server (binary name `office-mcp`) that replaces `office-docs-mcp`. It wraps
[`office_oxide`](https://crates.io/crates/office_oxide) and adds one guarantee office_oxide alone
doesn't have: **edits are checked, and untouched content stays untouched.** Every edit patches the
original file: each part the edit doesn't need is copied across still compressed, byte for byte. The result is written to a temporary file and re-read, and it only
goes into place if nothing was lost. A failed edit leaves your original exactly as it was.

## What it actually does

Full read/create/edit support for `.docx`, `.xlsx`, `.pptx`. **Not** a universal Office file
handler — see "Known limitations" below before you rely on it for anything outside that.

| Tool | Does |
|---|---|
| `office_inspect` | Format, zip part list, core properties — the debug tool for a fidelity failure |
| `docx_read` / `docx_create` / `docx_append_paragraph` / `docx_replace_text` / `docx_insert_table` / `docx_insert_image` | Full docx surface |
| `xlsx_read` / `xlsx_create` / `xlsx_write_cells` | xlsx surface (see limitations — no sheet-add/formatting/freeze-panes on an existing file) |
| `pptx_read` / `pptx_create` / `pptx_replace_text` / `pptx_add_slide` / `pptx_insert_image` / `pptx_insert_table` / `pptx_set_notes` | Full pptx surface |

The tools are verified over real MCP stdio JSON-RPC (`initialize` → `tools/list` →
`tools/call`), not just at the Rust function level — including the three deliberate error paths
(`_create` refusing to overwrite, writing to a nonexistent sheet, setting notes on a nonexistent
slide).

## Known limitations (read before you trust this on an unfamiliar file)

- **Legacy binary formats (`.doc`/`.xls`/`.ppt`) are not supported.** The underlying library can
  technically read some of them, with documented bugs that silently lose up to 84% of a `.doc`
  file's content — not something to build on. No write/edit support exists for these at all.
  Fixing this (Phase 1) requires installing LibreOffice first, which hasn't been asked for or
  done yet.
- **xlsx**: `xlsx_write_cells` sets values in the sheets a workbook already has, adding cells and
  rows as needed. It cannot add sheets, write formulas, or set formatting or freeze panes on an
  existing file. It refuses to rename table columns, change one cell of an array formula, or write
  to a cell hidden by a merge.
- **Formula results are not recalculated.** After a cell write, Excel does that when it opens the
  file; until then, reading the file can return old results. The tool says so when it applies.
- **docx/pptx structural edits** add content at the end of the document or deck, and save to a
  new file. Files in the Strict Open XML variant can be read but not edited.
- **Find and replace** is case-sensitive and not recorded as a tracked change. A match that crosses a
  link, tracked change, field, tab or line break is left alone, and the result says how many were.
- **Not yet checked in Microsoft Office itself.** Results are checked with automated tests on Linux,
  macOS and Windows, but no one has yet confirmed them in desktop Word, Excel or PowerPoint.
- Charts, macros/VBA, pivot table authoring, SmartArt, and animations are not supported for
  authoring in any mode.

## Architecture

```
crates/
  office-core/   office_oxide adapter, in-place package editing, and the fidelity checks on save
  office-docx/   docx read/create/edit, built only on office-core
  office-xlsx/   xlsx read/create/edit, built only on office-core
  office-pptx/   pptx read/create/edit, built only on office-core
  office-mcp/    the rmcp stdio server (binary: office-mcp)
xtask/           cargo xtask fetch-fixtures / corpus / diff-report
tests/fixtures/  real files from MIT-licensed projects, checksummed in MANIFEST.toml
tests/validator/ checks edited files with Microsoft's Open XML SDK (needs .NET 10)
docs/adr/        the two decisions worth reading before changing core behavior
```

See `docs/adr/0001-office-core-vs-office-oxide.md` for why this wraps office_oxide instead of
writing OOXML parsing from scratch, and the exact shape of the fidelity guarantee (and its
stated gap). See `docs/adr/0002-fixture-sourcing.md` for where test fixtures come from and why
none of the user's own real documents are in this repo.

## Build & test

```bash
cargo build --release -p office-mcp
cargo test --workspace
cargo run -p xtask -- fetch-fixtures      # verify fixture checksums
cargo run -p xtask -- diff-report <file>  # inspect a file's part list by hand
```

The tests make every kind of edit to real Word, Excel and PowerPoint files with charts, tracked
changes, pivot tables, macros and more, and check that nothing else in them changed. To do that with
your own files, and then compare the errors Microsoft's validator finds before and after each edit:

```bash
cargo run --release -p xtask -- corpus <folder> target/results   # target/results must not exist yet
dotnet run -c Release --project tests/validator -- target/results
```

## Register with Claude Code

```bash
claude mcp add inkwell -s user -- /path/to/Inkwell/target/release/office-mcp
```

## License

[MIT](LICENSE). The test fixtures come from other MIT-licensed projects; see
`tests/fixtures/MANIFEST.toml`.
