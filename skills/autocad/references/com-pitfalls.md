# Windows COM Pitfalls & Troubleshooting

## 1. Supported ProgIDs

| CAD Software | COM ProgID |
| :--- | :--- |
| Autodesk AutoCAD | `AutoCAD.Application` |
| ZWCAD (中望 CAD) | `ZWCAD.Application` |
| GstarCAD (浩辰 CAD) | `GCAD.Application` or `GstarCAD.Application` |

`connect_cad()` probes these in order using `GetActiveObject`. If multiple CAD
products are running simultaneously, pass `--progid <ProgID>`.

## 2. Python Bitness & `pywin32`

- Modern AutoCAD, ZWCAD, and GstarCAD releases are **64-bit**. Use **64-bit
  Python** to avoid COM marshaling or `REGDB_E_CLASSNOTREG` failures.
- Install `pywin32` on Windows:
  ```powershell
  pip install -r skills/autocad/scripts/requirements.txt
  ```
- If `import win32com.client` fails after installation, run:
  ```powershell
  python -m pywin32_postinstall -install
  ```
- **Administrator mismatch**: If CAD is running as Administrator and your shell
  is not (or vice versa), Windows UIPI blocks `GetActiveObject` with
  `MK_E_UNAVAILABLE`. Run both at the same privilege level.

## 3. COM Busy Errors (`RPC_E_CALL_REJECTED`)

When AutoCAD is mid-command, panning, saving, or displaying a modal dialog, COM
calls fail with:
- `RPC_E_CALL_REJECTED` (`-2147418111` / `0x80010001`)
- `RPC_E_SERVERCALL_RETRYLATER` (`-2147417846` / `0x8001010A`)

`com_retry()` retries up to 8 times with exponential backoff (capped at 2s).
If retries still fail, check whether AutoCAD has an active modal dialog or
unfinished interactive prompt (press `ESC` in AutoCAD).

## 4. SafeArray / `VARIANT` Coordinates

Late-bound COM requires explicit typed SAFEARRAYs:
- 3D points: `VARIANT(VT_ARRAY | VT_R8, (x, y, z))` (`pt3d()`)
- Lightweight polyline vertices: flattened `VARIANT(VT_ARRAY | VT_R8, (x0, y0, x1, y1, ...))` (`pts2d()`)
- Hatch loop boundaries: `VARIANT(VT_ARRAY | VT_DISPATCH, (ent,))` (`obj_array()`)

Always use the helpers in `autocad_com.py` rather than passing raw Python lists.

## 5. AutoCAD Color Index (ACI) Quick Reference

| Value | Color |
| :--- | :--- |
| `0` | ByBlock |
| `1` | Red |
| `2` | Yellow |
| `3` | Green |
| `4` | Cyan |
| `5` | Blue |
| `6` | Magenta |
| `7` | White / Black (depends on background) |
| `8` | Dark Gray |
| `9` | Light Gray |
| `256` | ByLayer (default) |

## 6. `SendCommand` Tips

- `SendCommand` executes asynchronously in AutoCAD's command line queue.
- Commands must end with a newline (`\n`) or space; `send_command()` appends
  `\n` automatically unless `--raw` is passed.
- Escape AutoCAD command prompts carefully (e.g., use `ZOOM E` or
  `(command "_.-PURGE" "_A" "*" "_N")`).

## 7. PDF Export Plotter Names & Synchronous Plotting

`doc export-pdf` tries these built-in plotters in order when `--plotter` is not
provided:
1. `DWG To PDF.pc3`
2. `AutoCAD PDF (General Documentation).pc3`
3. `ZWCAD PDF(General Documentation).pc3`
4. `GstarCAD PDF.pc3`

On AutoCAD 2026+, `BACKGROUNDPLOT` defaults to `2`, which causes `PlotToFile()`
to return `True` asynchronously without writing the file immediately.
`doc_export_pdf()` automatically calls `RefreshPlotDeviceInfo()`, sets
`QuietErrorMode = True`, temporarily sets `BACKGROUNDPLOT = 0` (restored in
`finally`), and verifies that the PDF file exists on disk.

On localized or customized installations, list your available `.pc3` files and
pass `--plotter "<name>.pc3"` explicitly.

## 8. Multiple Open Drawings with the Same Filename

If two drawings with the same basename are open (for example, a read-only file
from a download/chat folder and a writable drawing in `Documents`), passing a
short `--doc name.dwg` is ambiguous and will raise `CADConnectionError` listing
all matching full paths. Run `doc list` first (which reports `full_name` and
`read_only`) and pass the exact full path via `--doc "C:\path\to\file.dwg"`.

Calling `doc save` on a read-only or never-saved drawing raises a clear
`CADOperationError`; use `doc save-as --path <dwg>` instead.

## 9. Unloaded Linetypes (`CENTER`, `DASHED`, `HIDDEN`)

Assigning a non-continuous linetype (such as `CENTER`) to a layer or entity
fails in AutoCAD unless that linetype has been loaded into the drawing first.
`layer ensure`, `layer update`, `draw *`, and `modify --action set-linetype`
automatically check `doc.Linetypes` and load missing definitions from
`acadiso.lin` / `acad.lin` (and ZWCAD equivalents).

## 10. PowerShell 5.1 Inline JSON Quoting

Windows PowerShell 5.1 strips unescaped inner double quotes when passing
arguments to native `python.exe` (e.g., `--attrs '{"ID":"D1"}'` becomes
`{ID:D1}`). Escape inner quotes as `'{\"ID\":\"D1\"}'` or use `batch --file`
for complex JSON payloads.

