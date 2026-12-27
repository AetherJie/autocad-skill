# AutoCAD Skill (`autocad-skill`)

[中文](./README.md) | **English**

[![CI](https://github.com/AetherJie/autocad-skill/actions/workflows/ci.yml/badge.svg)](https://github.com/AetherJie/autocad-skill/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

A **Windows COM (`pywin32`)** real-time CAD automation Agent Skill that lets AI assistants drive live **Autodesk AutoCAD**, **ZWCAD**, and **GstarCAD** sessions for 2D drafting, layer management, entity queries/statistics, block BOM extraction, PDF export, and batch execution.

> Compatible with `npx skills add` (Claude Code, Cursor, Codex, etc.) and Antigravity plugins (root `plugin.json` included).

## Features

- **2D Drawing**: Lines, lightweight polylines, rectangles, circles, arcs (degree input converted to radians), single-line `Text`, `MText`, hatches, and dimensions (aligned, linear/rotated, radial, diametric).
- **Layers & Entity Modification**: List, ensure, switch current, and update layers (on/off, freeze, lock, ACI color, linetype, lineweight) with active-layer freeze protection; batch modify entities (`set-layer`, `set-color`, `set-linetype`, `move`, `copy`, `scale`, `rotate`, `set-text`, `delete`).
- **Query & Analytics**: Filter entities by layer, type, handles, or text; aggregate counts, total length, and total area; export UTF-8-SIG CSV files.
- **Blocks & Document Control**: List and insert blocks, read/update attributes, extract block BOMs (with CSV export); document info/list/new/open/save/save-as/close/zoom/regen/PDF export; raw `SendCommand`.
- **Production Reliability**:
  - Auto-probes `AutoCAD.Application`, `ZWCAD.Application`, `GCAD.Application`, and `GstarCAD.Application` (overridable via `--progid`).
  - Exponential backoff retry (`com_retry`) for transient COM busy errors (`RPC_E_CALL_REJECTED`).
  - Automatic `StartUndoMark` / `EndUndoMark` grouping for single-step `Ctrl+Z` undo.
  - JSON `batch` executor supporting `"$0"` / `"$id"` handle references across steps.

## Supported CAD Applications

| Application | Default ProgID |
| :--- | :--- |
| Autodesk AutoCAD | `AutoCAD.Application` |
| ZWCAD | `ZWCAD.Application` |
| GstarCAD | `GCAD.Application` / `GstarCAD.Application` |

## Installation

### 1. Install the Skill

Using the `skills` CLI (Claude Code, Cursor, Codex, etc.):

```bash
npx skills add AetherJie/autocad-skill
```

Or copy `skills/autocad` into your workspace customization folder (e.g., `.agents/skills/autocad`). The root `plugin.json` also supports Antigravity plugin installation.

### 2. Install Python Dependencies (Windows)

> Requires Windows and 64-bit Python 3.9+ (matching CAD bitness).

```powershell
pip install -r skills/autocad/scripts/requirements.txt
```

## Quick Start

All CLI commands emit structured JSON (`{"ok": true, "data": ...}`):

```powershell
# 1. Inspect the running CAD session and active drawing
python skills/autocad/scripts/acad_cli.py doc info --pretty

# 2. Explicitly target ZWCAD
python skills/autocad/scripts/acad_cli.py --progid ZWCAD.Application doc info

# 3. Run the sample room plan batch in a single UndoMark
python skills/autocad/scripts/acad_cli.py batch --file skills/autocad/examples/floor_plan_batch.json --pretty

# 4. Query entities and export CSV
python skills/autocad/scripts/acad_cli.py query --layer A-WALL --csv walls.csv

# 5. Aggregate counts, total length, and total area
python skills/autocad/scripts/acad_cli.py stats --pretty

# 6. Export block BOM to CSV
python skills/autocad/scripts/acad_cli.py block bom --csv bom.csv

# 7. Export drawing extents to PDF
python skills/autocad/scripts/acad_cli.py doc export-pdf --output drawing.pdf
```

See [skills/autocad/references/commands.md](./skills/autocad/references/commands.md) for the complete CLI and `batch` JSON schema, and [skills/autocad/references/com-pitfalls.md](./skills/autocad/references/com-pitfalls.md) for Windows COM troubleshooting.

## Repository Layout

```text
autocad-skill/
├── plugin.json                         # Antigravity plugin manifest
├── README.md                           # Chinese README
├── README_EN.md                        # English README
├── LICENSE                             # MIT License
├── .github/workflows/ci.yml            # GitHub Actions (Ubuntu + Windows)
├── tests/
│   └── test_autocad_skill.py           # Mocked unit tests (no CAD required)
└── skills/
    └── autocad/
        ├── SKILL.md                    # Skill definition & instructions
        ├── scripts/
        │   ├── __init__.py
        │   ├── requirements.txt        # pywin32>=306 (Windows only)
        │   ├── autocad_com.py          # COM attach, retry, VARIANT, UndoMark
        │   ├── acad_ops.py             # Drawing/layer/query/modify/block/doc ops
        │   └── acad_cli.py             # JSON CLI entrypoint
        ├── references/
        │   ├── commands.md             # Full CLI & batch reference
        │   └── com-pitfalls.md         # COM troubleshooting & ACI colors
        └── examples/
            ├── floor_plan_batch.json   # Sample room layout batch JSON
            └── custom_script.py        # Direct Python API usage example
```

## Running Tests

Tests run completely offline with in-memory COM fakes (no AutoCAD or `pywin32` required):

```bash
python -m unittest discover -s tests -v
```

## License

[MIT](./LICENSE) © 2026 AetherJie
