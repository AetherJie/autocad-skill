# CLI & Batch JSON Reference

All commands are invoked relative to the directory containing `SKILL.md`:

```powershell
python "<path/to/this/skill>/scripts/acad_cli.py" [GLOBAL_FLAGS] <group> [action] [options]
```

## Global Flags

| Flag | Description |
| :--- | :--- |
| `--progid <str>` | Explicit COM ProgID (e.g., `AutoCAD.Application`, `ZWCAD.Application`, `GCAD.Application`, `GstarCAD.Application`). |
| `--launch` | Launch a CAD instance via `Dispatch` if none is currently running. |
| `--doc <name>` | Target a specific open document by `Name` or `FullName`. |
| `--no-undo` | Disable `StartUndoMark` / `EndUndoMark` wrapping. |
| `--pretty` | Pretty-print the JSON output with indentation. |

## Output Envelope

Success (exit code `0`):
```json
{"ok": true, "data": { ... }}
```

Error (exit code `1`):
```json
{"ok": false, "error": {"type": "CADConnectionError", "message": "..."}}
```

## Subcommand Groups

### `doc`

- `doc info` — returns ProgID, app name, version, active drawing name/path, saved state, active layer, model/paper entity counts.
- `doc list` — lists open documents (including `full_name`, `saved`, `read_only`, `is_active`).
- `doc activate` — activates the document selected by `--doc` and brings it to the foreground.
- `doc new [--template <dwt>]`
- `doc open --path <dwg> [--read-only]`
- `doc save`
- `doc save-as --path <dwg>`
- `doc close [--save]`
- `doc zoom --mode <extents|all|previous|window> [--min x,y] [--max x,y]`
- `doc regen [--viewport <active|all>]`
- `doc export-pdf --output <pdf> [--plotter <pc3>] [--paper-size <name>] [--style-sheet <ctb>]`

### `draw`

Common flags on all draw subcommands: `--layer <name>`, `--color <ACI int>`, `--space <model|paper>`.

- `draw line --start x,y[,z] --end x,y[,z] [--linetype <name>]`
- `draw polyline --points "x1,y1;x2,y2;..." [--closed] [--width <float>] [--linetype <name>]`
  (also accepts JSON array string `'[[0,0],[100,0],[100,50]]'`)
- `draw rect --c1 x1,y1 --c2 x2,y2 [--width <float>] [--linetype <name>]`
- `draw circle --center x,y[,z] --radius <r> [--linetype <name>]`
- `draw arc --center x,y[,z] --radius <r> --start-angle <deg> --end-angle <deg> [--linetype <name>]`
- `draw text --text "..." --pos x,y[,z] [--height 2.5] [--rotation 0] [--align left|center|right|middle|middle-left|middle-center|middle-right] [--style <name>]`
- `draw mtext --text "..." --pos x,y[,z] [--width 100] [--height <h>] [--rotation 0]`
- `draw hatch --handles h1,h2 [--pattern SOLID] [--scale 1.0] [--angle 0] [--non-associative]`
- `draw dim --type <aligned|linear|rotated|radial|diametric> --p1 x,y --p2 x,y [--text-pos x,y] [--angle 0] [--leader-len 10] [--text-override "%%C22"] [--text-height 3.5] [--arrow-size 2.8] [--precision 0]`

### `layer`

- `layer list`
- `layer ensure --name <name> [--color <int>] [--linetype <str>] [--on <bool>] [--freeze <bool>] [--lock <bool>] [--lineweight <int>]`
- `layer update --name <name> [--color <int>] [--linetype <str>] [--on <bool>] [--freeze <bool>] [--lock <bool>] [--lineweight <int>]`
- `layer set-current --name <name>`

### `query`

```powershell
query [--layer <name>] [--type <alias|ObjectName>] [--handles h1,h2] [--text-contains <str>] [--space <model|paper>] [--limit <n>] [--csv <path>]
```

Type aliases: `line`, `polyline` (`lwpolyline`, `poly`), `circle`, `arc`, `text`, `mtext`, `hatch`, `block` (`blockref`, `insert`), `dimension` (`dim`).

### `stats`

```powershell
stats [--layer <name>] [--type <alias|ObjectName>] [--space <model|paper>] [--csv <path>]
```

Returns `total_count`, `total_length`, `total_area`, `by_type`, and `by_layer`.

### `modify`

```powershell
modify --action <action> [filters] [action params]
```

Filters: `--handles`, `--layer`, `--type`, `--text-contains`, `--space`.

| Action | Required Params |
| :--- | :--- |
| `set-layer` | `--new-layer <name>` |
| `set-color` | `--color <ACI int>` |
| `set-linetype` | `--linetype <name>` |
| `move` | `--offset dx,dy[,dz]` |
| `copy` | `--offset dx,dy[,dz]` |
| `scale` | `--factor <float>` (optional `--base x,y[,z]`) |
| `rotate` | `--angle <deg>` (optional `--base x,y[,z]`) |
| `set-text` | `--text "..."` |
| `delete` | *(none — confirm with user before broad deletes)* |

### `block`

- `block list [--include-system]`
- `block insert --name <blk> --pos x,y[,z] [--xscale 1] [--yscale 1] [--zscale 1] [--rotation 0] [--layer <name>] [--attrs '{"TAG":"VAL"}']`
- `block attrs --handle <h>`
- `block set-attr --handle <h> --tag <TAG> --value <VAL>`
- `block bom [--layer <name>] [--space <model|paper>] [--csv <path>]`

### `cmd`

- `cmd --command "<AutoCAD command>" [--raw]` (appends `\n` automatically unless `--raw` is specified).

### `batch`

Execute a JSON array of operations inside a single UndoMark:

```powershell
batch --file plan.json [--continue-on-error]
batch --json '[{"op": "draw.line", "start": [0,0], "end": [100,0]}]'
Get-Content plan.json | python "<path/to/this/skill>/scripts/acad_cli.py" batch --file -
```

Supported `op` values: `draw.line`, `draw.polyline`, `draw.rect`, `draw.circle`, `draw.arc`, `draw.text`, `draw.mtext`, `draw.hatch`, `draw.dim`, `layer.list`, `layer.ensure`, `layer.set_current`, `layer.update`, `query`, `stats`, `modify`, `block.list`, `block.insert`, `block.attrs`, `block.set_attr`, `block.bom`, `doc.info`, `doc.list`, `doc.activate`, `doc.new`, `doc.open`, `doc.save`, `doc.save_as`, `doc.close`, `doc.zoom`, `doc.regen`, `doc.export_pdf`, `cmd.send`.

#### Batch Field Aliases

Hyphenated keys (such as `text-override` or `start-angle`) are normalized to
snake_case automatically. Both canonical Python parameter names and CLI
shorthand aliases are accepted:

| Operation | Canonical Parameter | Accepted CLI Alias |
| :--- | :--- | :--- |
| `draw.rect` | `corner1`, `corner2` | `c1`, `c2` |
| `draw.text`, `draw.mtext`, `block.insert` | `position` | `pos` |
| `draw.hatch` | `boundary_handles` | `handles` |
| `draw.dim` | `dim_type` | `type` |
| `query`, `stats`, `modify` | `entity_type`, `csv_path` | `type`, `csv` |
| `block.bom` | `csv_path` | `csv` |
| `doc.export_pdf` | `output_path` | `output` |
| `doc.zoom` | `min_pt`, `max_pt` | `min`, `max` |

#### Handle References (`$ref`)

Each step returning a `handle` registers:
- `"$<index>"` (0-based step index, e.g., `"$2"`)
- `"$<id>"` if the step includes `"id": "room_outline"`

Later steps can pass `"$room_outline"` or `"$2"` anywhere in their arguments (for example, `boundary_handles: ["$room_outline"]` in `draw.hatch`).
