---
name: autocad
description: >-
  Control live Autodesk AutoCAD, ZWCAD, or GstarCAD sessions on Windows via COM
  (pywin32). Use when the user asks to draw 2D geometry (lines, polylines,
  rectangles, circles, arcs, text, mtext, hatches, dimensions), manage layers or
  entity properties, query/count/measure entities, export CSV/BOM reports,
  insert or edit blocks and attributes, control documents or viewports, export
  drawings to PDF, or send raw AutoCAD commands.
---

# AutoCAD Windows COM Skill

Automate a live 2D CAD session on Windows through the bundled Python CLI
([acad_cli.py](./scripts/acad_cli.py)), which wraps `pywin32` COM calls with:

- Automatic ProgID detection across **AutoCAD**, **ZWCAD**, and **GstarCAD**
  (with `--progid` override).
- Exponential-backoff retries for transient COM busy errors
  (`RPC_E_CALL_REJECTED`).
- Automatic `StartUndoMark` / `EndUndoMark` grouping so users can revert an
  entire change with a single `Ctrl+Z`.
- Structured JSON stdout (`{"ok": true, "data": ...}` or
  `{"ok": false, "error": {...}}`).

## Prerequisites

- **OS**: Windows with Autodesk AutoCAD, ZWCAD, or GstarCAD installed.
- **Python**: 64-bit Python 3.9+ (must match CAD bitness).
- **Dependency**: `pip install "pywin32>=306"` (or `pip install -r "<path/to/this/skill>/scripts/requirements.txt"`).

> **Script path note**: All commands below invoke `<path/to/this/skill>/scripts/acad_cli.py`,
> resolved relative to the directory containing this `SKILL.md` file (not your
> project's current working directory).

## Standard Workflow

1. **Check the live connection first** (before making any edits):
   ```powershell
   python "<path/to/this/skill>/scripts/acad_cli.py" doc info --pretty
   ```
   Pass `--progid ZWCAD.Application` (or `GCAD.Application` /
   `GstarCAD.Application`) to target a specific CAD product, or `--launch`
   only when the user wants to start a new CAD instance.
2. **Prefer `batch` for multi-step drawings**:
   Put related layers, geometry, hatches, dimensions, and zoom into one JSON
   payload executed via `batch`. Everything runs inside a single UndoMark, and
   later steps can reference earlier handles using `"$0"`, `"$1"`, or custom
   `"$id"` placeholders.
3. **Verify results**:
   After drawing or modifying entities, run `stats`, `query`, and optionally
   `doc zoom --mode extents` to confirm entity counts, lengths, areas, and
   framing.

## Command Cheatsheet

Run commands via `python "<path/to/this/skill>/scripts/acad_cli.py" [GLOBAL_FLAGS] <group> ...`:

- **Document & View**: `doc info`, `doc list`, `doc activate`, `doc new`, `doc open`,
  `doc save`, `doc save-as`, `doc close`, `doc zoom --mode extents`,
  `doc regen`, `doc export-pdf --output out.pdf`
- **2D Drawing**: `draw line`, `draw polyline`, `draw rect`, `draw circle`,
  `draw arc`, `draw text`, `draw mtext`, `draw hatch`, `draw dim`
- **Layers**: `layer list`, `layer ensure`, `layer update`, `layer set-current`
- **Query & Stats**: `query [--layer ...] [--type ...] [--csv out.csv]`,
  `stats [--csv out.csv]`
- **Modify**: `modify --action <set-layer|set-color|set-linetype|move|copy|scale|rotate|set-text|delete>`
- **Blocks & BOM**: `block list`, `block insert`, `block attrs`,
  `block set-attr`, `block bom [--csv bom.csv]`
- **Raw Command**: `cmd --command "ZOOM E"`
- **Batch Execution**: `batch --file plan.json` (or `--json '[...]'`, or `--file -` for stdin)

Global flags: `--progid <ProgID>`, `--launch`, `--doc <name>`, `--no-undo`, `--pretty`.

## Safety & Reliability Guidelines

- **Confirm destructive actions**: Ask the user before running `modify --action delete`
  with broad filters (no `--handles`) or `doc close` without `--save`.
- **Single-step undo**: Keep undo grouping enabled (do not pass `--no-undo`) so
  the user can press `Ctrl+Z` if a drawing step needs adjustment.
- **Disambiguate duplicate open drawings**: Run `doc list` when multiple
  drawings are open and pass the full path to `--doc` whenever two drawings
  share the same filename (e.g., a read-only copy vs. a writable drawing).
- **Avoid freezing the active layer**: Switch active layers before calling
  `layer update --freeze true`.
- **Handle busy states**: If a modal dialog is open inside AutoCAD, COM calls
  eventually time out after retrying—ask the user to close the dialog and retry.

## References & Examples

- Full CLI & `batch` JSON schema: [commands.md](./references/commands.md)
- COM troubleshooting, ProgIDs, ACI colors, PDF plotters: [com-pitfalls.md](./references/com-pitfalls.md)
- Sample room plan batch JSON: [floor_plan_batch.json](./examples/floor_plan_batch.json)
- Direct Python API example: [custom_script.py](./examples/custom_script.py)
