# Inkwell

**Read, create, and edit real Office files — docx, xlsx, pptx — without silently losing content.**

Inkwell is an MCP server (binary name `office-mcp`) that replaces `office-docs-mcp`. It wraps
[`office_oxide`](https://crates.io/crates/office_oxide) and adds one guarantee office_oxide alone
doesn't have: **edits are checked, and untouched content stays untouched.** Structural docx and
pptx edits patch the original file: every part the edit doesn't need is copied across still
compressed, byte for byte. The result is written to a temporary file and re-read, and it only
goes into place if nothing was lost. A failed edit leaves your original exactly as it was.

## What it actually does

Full read/create/edit support for `.docx`, `.xlsx`, `.pptx`. **Not** a universal Office file
handler — see "Known limitations" below before you rely on it for anything outside that.

| Tool | Does |
|---|---|
| `office_inspect` | Format, zip part list, core properties — the debug tool for a fidelity failure |
| `docx_read` / `docx_create` / `docx_append_paragraph` / `docx_replace_text` / `docx_insert_table` / `docx_insert_image` | Full docx surface |
| `xlsx_read` / `xlsx_create` / `xlsx_write_cells` | xlsx surface (see limitations — no sheet-add/formatting/freeze-panes on an existing file) |
| `pptx_read` / `pptx_create` / `pptx_add_slide` / `pptx_insert_image` / `pptx_insert_table` / `pptx_set_notes` | Full pptx surface |

All 16 tools are verified over real MCP stdio JSON-RPC (`initialize` → `tools/list` →
`tools/call`), not just at the Rust function level — including the three deliberate error paths
(`_create` refusing to overwrite, writing to a nonexistent sheet, setting notes on a nonexistent
slide).

## Known limitations (read before you trust this on an unfamiliar file)

- **Legacy binary formats (`.doc`/`.xls`/`.ppt`) are not supported.** The underlying library can
  technically read some of them, with documented bugs that silently lose up to 84% of a `.doc`
  file's content — not something to build on. No write/edit support exists for these at all.
  Fixing this (Phase 1) requires installing LibreOffice first, which hasn't been asked for or
  done yet.
- **xlsx**: `xlsx_write_cells` can only set a value in a cell that already exists on an already-
  existing sheet. It cannot add sheets, set formatting, or set freeze panes on an existing file —
  those are only possible via `xlsx_create` (a brand-new workbook). Freeze panes has **no** write
  support anywhere, creation included — the underlying library simply doesn't have it.
- **docx/pptx structural edits** add content at the end of the document or deck, and save to a
  new file. Files in the Strict Open XML variant can be read but not edited this way.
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
xtask/           cargo xtask fetch-fixtures / diff-report
tests/fixtures/  real, Office-authored fixtures (MIT-licensed), checksummed in MANIFEST.toml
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

The tests include real Word and PowerPoint files, and check that each structural edit leaves every
unrelated part of the file identical.

## Register with Claude Code

```bash
claude mcp add inkwell -s user -- /path/to/Inkwell/target/release/office-mcp
```

## License

MIT.
