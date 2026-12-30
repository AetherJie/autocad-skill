"""Command-line interface for AutoCAD / ZWCAD / GstarCAD COM automation.

Always prints a single JSON object to stdout:
    {"ok": true, "data": ...}
    {"ok": false, "error": {"type": "...", "message": "..."}}
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from typing import Any, Callable, Dict, List, NoReturn, Sequence, Set

try:
    from . import acad_ops
    from .autocad_com import (
        AutoCADError,
        CADConnection,
        CADOperationError,
        connect_cad,
        undo_group,
    )
except ImportError:
    import acad_ops  # type: ignore[no-redef]
    from autocad_com import (  # type: ignore[no-redef]
        AutoCADError,
        CADConnection,
        CADOperationError,
        connect_cad,
        undo_group,
    )


def _parse_point(raw: str) -> List[float]:
    parts = [p.strip() for p in raw.split(",") if p.strip()]
    if len(parts) not in (2, 3):
        raise argparse.ArgumentTypeError(
            f"Invalid point '{raw}'. Use 'x,y' or 'x,y,z'."
        )
    try:
        return [float(p) for p in parts]
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"Non-numeric point '{raw}'.") from exc


def _parse_points_list(raw: str) -> List[List[float]]:
    text = raw.strip()
    if text.startswith("["):
        try:
            data = json.loads(text)
            return [[float(c) for c in pt] for pt in data]
        except Exception as exc:
            raise CADOperationError(f"Invalid JSON points array: {exc}") from exc
    return [_parse_point(chunk) for chunk in text.split(";") if chunk.strip()]


def _parse_csv_list(raw: str | None) -> List[str] | None:
    if not raw:
        return None
    items = [p.strip() for p in raw.split(",") if p.strip()]
    return items or None


def _parse_bool(raw: str | None) -> bool | None:
    if raw is None:
        return None
    val = raw.strip().lower()
    if val in ("1", "true", "yes", "on"):
        return True
    if val in ("0", "false", "no", "off"):
        return False
    raise argparse.ArgumentTypeError(f"Expected boolean value, got '{raw}'.")


def _parse_json_obj(raw: str | None) -> Dict[str, Any] | None:
    if not raw:
        return None
    try:
        obj = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise CADOperationError(f"Invalid JSON object: {exc}") from exc
    if not isinstance(obj, dict):
        raise CADOperationError("Expected a JSON object.")
    return obj


def _load_batch_payload(args: argparse.Namespace) -> List[Dict[str, Any]]:
    if args.file == "-":
        raw_text = sys.stdin.read()
    elif args.file:
        raw_text = Path(args.file).read_text(encoding="utf-8")
    elif args.json:
        raw_text = args.json
    else:
        raise CADOperationError("Provide either --file <path|- > or --json '<array>'.")
    try:
        data = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise CADOperationError(f"Invalid batch JSON: {exc}") from exc
    if isinstance(data, dict) and "operations" in data:
        data = data["operations"]
    if not isinstance(data, list):
        raise CADOperationError("Batch JSON must be an array of operations (or {'operations': [...]}).")
    return data


class CADArgumentError(AutoCADError):
    """Raised when CLI arguments fail parsing or validation."""


class _JsonArgumentParser(argparse.ArgumentParser):
    """ArgumentParser that raises :class:`CADArgumentError` instead of printing to stderr."""

    def error(self, message: str) -> NoReturn:
        raise CADArgumentError(message)


def build_parser() -> argparse.ArgumentParser:
    parser = _JsonArgumentParser(
        prog="acad_cli",
        description="Real-time Windows COM CLI for AutoCAD, ZWCAD, and GstarCAD.",
    )
    parser.add_argument("--progid", help="Explicit COM ProgID (e.g., AutoCAD.Application, ZWCAD.Application).")
    parser.add_argument("--launch", action="store_true", help="Launch CAD if no running instance is found.")
    parser.add_argument("--doc", help="Target open document name or full path.")
    parser.add_argument("--no-undo", action="store_true", help="Disable StartUndoMark/EndUndoMark wrapping.")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON output.")

    sub = parser.add_subparsers(dest="group", required=True)

    # ---- doc ----
    p_doc = sub.add_parser("doc", help="Document, view, and PDF export operations.")
    doc_sub = p_doc.add_subparsers(dest="action", required=True)
    doc_sub.add_parser("info", help="Show active application and document metadata.")
    doc_sub.add_parser("list", help="List open documents.")
    doc_sub.add_parser("activate", help="Bring the target document (selected via --doc) to the foreground.")

    p_doc_new = doc_sub.add_parser("new", help="Create a new drawing.")
    p_doc_new.add_argument("--template", help="Optional .dwt template path.")

    p_doc_open = doc_sub.add_parser("open", help="Open an existing drawing.")
    p_doc_open.add_argument("--path", required=True)
    p_doc_open.add_argument("--read-only", action="store_true")

    doc_sub.add_parser("save", help="Save the active drawing.")

    p_doc_saveas = doc_sub.add_parser("save-as", help="Save the active drawing to a new path.")
    p_doc_saveas.add_argument("--path", required=True)

    p_doc_close = doc_sub.add_parser("close", help="Close the active drawing.")
    p_doc_close.add_argument("--save", action="store_true")

    p_doc_zoom = doc_sub.add_parser("zoom", help="Zoom viewport.")
    p_doc_zoom.add_argument("--mode", default="extents", choices=("extents", "all", "previous", "window"))
    p_doc_zoom.add_argument("--min", dest="min_pt", type=_parse_point)
    p_doc_zoom.add_argument("--max", dest="max_pt", type=_parse_point)

    p_doc_regen = doc_sub.add_parser("regen", help="Regenerate drawing display.")
    p_doc_regen.add_argument("--viewport", default="active", choices=("active", "all"))

    p_doc_pdf = doc_sub.add_parser("export-pdf", help="Export drawing extents to PDF.")
    p_doc_pdf.add_argument("--output", required=True)
    p_doc_pdf.add_argument("--plotter")
    p_doc_pdf.add_argument("--paper-size")
    p_doc_pdf.add_argument("--style-sheet")

    # ---- draw ----
    p_draw = sub.add_parser("draw", help="2D drawing primitives.")
    draw_sub = p_draw.add_subparsers(dest="action", required=True)

    def _add_common_draw(sp: argparse.ArgumentParser) -> None:
        sp.add_argument("--layer")
        sp.add_argument("--color", type=int)
        sp.add_argument("--space", default="model", choices=("model", "paper"))

    p_line = draw_sub.add_parser("line", help="Draw a line segment.")
    p_line.add_argument("--start", required=True, type=_parse_point)
    p_line.add_argument("--end", required=True, type=_parse_point)
    p_line.add_argument("--linetype")
    _add_common_draw(p_line)

    p_poly = draw_sub.add_parser("polyline", help="Draw a lightweight 2D polyline.")
    p_poly.add_argument("--points", required=True, help="JSON array or 'x,y;x,y;...'")
    p_poly.add_argument("--closed", action="store_true")
    p_poly.add_argument("--width", type=float)
    p_poly.add_argument("--linetype")
    _add_common_draw(p_poly)

    p_rect = draw_sub.add_parser("rect", help="Draw a closed rectangle.")
    p_rect.add_argument("--c1", required=True, type=_parse_point)
    p_rect.add_argument("--c2", required=True, type=_parse_point)
    p_rect.add_argument("--width", type=float)
    p_rect.add_argument("--linetype")
    _add_common_draw(p_rect)

    p_circle = draw_sub.add_parser("circle", help="Draw a circle.")
    p_circle.add_argument("--center", required=True, type=_parse_point)
    p_circle.add_argument("--radius", required=True, type=float)
    p_circle.add_argument("--linetype")
    _add_common_draw(p_circle)

    p_arc = draw_sub.add_parser("arc", help="Draw an arc (angles in degrees).")
    p_arc.add_argument("--center", required=True, type=_parse_point)
    p_arc.add_argument("--radius", required=True, type=float)
    p_arc.add_argument("--start-angle", required=True, type=float)
    p_arc.add_argument("--end-angle", required=True, type=float)
    p_arc.add_argument("--linetype")
    _add_common_draw(p_arc)

    p_text = draw_sub.add_parser("text", help="Draw single-line text.")
    p_text.add_argument("--text", required=True)
    p_text.add_argument("--pos", required=True, type=_parse_point)
    p_text.add_argument("--height", type=float, default=2.5)
    p_text.add_argument("--rotation", type=float, default=0.0)
    p_text.add_argument(
        "--align",
        choices=("left", "center", "right", "middle", "middle-left", "middle-center", "middle-right"),
    )
    p_text.add_argument("--style", help="Text style name (e.g., Standard).")
    _add_common_draw(p_text)

    p_mtext = draw_sub.add_parser("mtext", help="Draw multi-line text.")
    p_mtext.add_argument("--text", required=True)
    p_mtext.add_argument("--pos", required=True, type=_parse_point)
    p_mtext.add_argument("--width", type=float, default=100.0)
    p_mtext.add_argument("--height", type=float)
    p_mtext.add_argument("--rotation", type=float, default=0.0)
    _add_common_draw(p_mtext)

    p_hatch = draw_sub.add_parser("hatch", help="Create a hatch from boundary handles.")
    p_hatch.add_argument("--handles", required=True, help="Comma-separated entity handles.")
    p_hatch.add_argument("--pattern", default="SOLID")
    p_hatch.add_argument("--scale", type=float, default=1.0)
    p_hatch.add_argument("--angle", type=float, default=0.0)
    p_hatch.add_argument("--non-associative", action="store_true")
    _add_common_draw(p_hatch)

    p_dim = draw_sub.add_parser("dim", help="Create a dimension entity.")
    p_dim.add_argument("--type", required=True, dest="dim_type", choices=("aligned", "linear", "rotated", "radial", "diametric"))
    p_dim.add_argument("--p1", required=True, type=_parse_point)
    p_dim.add_argument("--p2", required=True, type=_parse_point)
    p_dim.add_argument("--text-pos", type=_parse_point)
    p_dim.add_argument("--angle", type=float, default=0.0)
    p_dim.add_argument("--leader-len", type=float, default=10.0)
    p_dim.add_argument("--text-override", help="Custom dimension label (e.g., '%%%%C22' for Ø22).")
    p_dim.add_argument("--text-height", type=float)
    p_dim.add_argument("--arrow-size", type=float)
    p_dim.add_argument("--precision", type=int)
    _add_common_draw(p_dim)

    # ---- layer ----
    p_layer = sub.add_parser("layer", help="Layer management.")
    layer_sub = p_layer.add_subparsers(dest="action", required=True)
    layer_sub.add_parser("list", help="List all layers.")

    def _add_layer_props(sp: argparse.ArgumentParser) -> None:
        sp.add_argument("--name", required=True)
        sp.add_argument("--color", type=int)
        sp.add_argument("--linetype")
        sp.add_argument("--on", type=_parse_bool)
        sp.add_argument("--freeze", type=_parse_bool)
        sp.add_argument("--lock", type=_parse_bool)
        sp.add_argument("--lineweight", type=int)

    _add_layer_props(layer_sub.add_parser("ensure", help="Create or update a layer."))
    _add_layer_props(layer_sub.add_parser("update", help="Update an existing layer."))

    p_layer_cur = layer_sub.add_parser("set-current", help="Set the active layer.")
    p_layer_cur.add_argument("--name", required=True)

    # ---- query ----
    p_query = sub.add_parser("query", help="Query entities with optional CSV export.")
    p_query.add_argument("--layer")
    p_query.add_argument("--type", dest="entity_type")
    p_query.add_argument("--handles", help="Comma-separated entity handles.")
    p_query.add_argument("--text-contains")
    p_query.add_argument("--space", default="model", choices=("model", "paper"))
    p_query.add_argument("--limit", type=int)
    p_query.add_argument("--csv")

    # ---- stats ----
    p_stats = sub.add_parser("stats", help="Aggregate entity counts, lengths, and areas.")
    p_stats.add_argument("--layer")
    p_stats.add_argument("--type", dest="entity_type")
    p_stats.add_argument("--space", default="model", choices=("model", "paper"))
    p_stats.add_argument("--csv")

    # ---- modify ----
    p_mod = sub.add_parser("modify", help="Batch modify matching entities.")
    p_mod.add_argument(
        "--action",
        required=True,
        choices=(
            "set-layer",
            "set-color",
            "set-linetype",
            "move",
            "copy",
            "scale",
            "rotate",
            "set-text",
            "delete",
        ),
    )
    p_mod.add_argument("--handles", help="Comma-separated entity handles.")
    p_mod.add_argument("--layer")
    p_mod.add_argument("--type", dest="entity_type")
    p_mod.add_argument("--text-contains")
    p_mod.add_argument("--space", default="model", choices=("model", "paper"))
    p_mod.add_argument("--new-layer")
    p_mod.add_argument("--color", type=int)
    p_mod.add_argument("--linetype")
    p_mod.add_argument("--offset", type=_parse_point)
    p_mod.add_argument("--base", type=_parse_point)
    p_mod.add_argument("--factor", type=float)
    p_mod.add_argument("--angle", type=float)
    p_mod.add_argument("--text")

    # ---- block ----
    p_blk = sub.add_parser("block", help="Block insertion, attributes, and BOM.")
    blk_sub = p_blk.add_subparsers(dest="action", required=True)

    p_blk_list = blk_sub.add_parser("list", help="List block definitions.")
    p_blk_list.add_argument("--include-system", action="store_true")

    p_blk_ins = blk_sub.add_parser("insert", help="Insert a block reference.")
    p_blk_ins.add_argument("--name", required=True)
    p_blk_ins.add_argument("--pos", required=True, type=_parse_point)
    p_blk_ins.add_argument("--xscale", type=float, default=1.0)
    p_blk_ins.add_argument("--yscale", type=float, default=1.0)
    p_blk_ins.add_argument("--zscale", type=float, default=1.0)
    p_blk_ins.add_argument("--rotation", type=float, default=0.0)
    p_blk_ins.add_argument("--layer")
    p_blk_ins.add_argument("--attrs", help="JSON object of tag->value pairs.")
    p_blk_ins.add_argument("--space", default="model", choices=("model", "paper"))

    p_blk_attrs = blk_sub.add_parser("attrs", help="Read block attributes by handle.")
    p_blk_attrs.add_argument("--handle", required=True)

    p_blk_setattr = blk_sub.add_parser("set-attr", help="Update a block attribute.")
    p_blk_setattr.add_argument("--handle", required=True)
    p_blk_setattr.add_argument("--tag", required=True)
    p_blk_setattr.add_argument("--value", required=True)

    p_blk_bom = blk_sub.add_parser("bom", help="Extract block bill of materials.")
    p_blk_bom.add_argument("--layer")
    p_blk_bom.add_argument("--space", default="model", choices=("model", "paper"))
    p_blk_bom.add_argument("--csv")

    # ---- cmd ----
    p_cmd = sub.add_parser("cmd", help="Send raw commands to AutoCAD.")
    p_cmd.add_argument("--command", required=True)
    p_cmd.add_argument("--raw", action="store_true", help="Do not append trailing newline.")

    # ---- batch ----
    p_batch = sub.add_parser("batch", help="Execute a JSON array of operations inside one UndoMark.")
    p_batch.add_argument("--file", help="Path to JSON file, or '-' for stdin.")
    p_batch.add_argument("--json", help="Inline JSON array string.")
    p_batch.add_argument("--continue-on-error", action="store_true")

    return parser


def _dispatch(args: argparse.Namespace, conn: CADConnection) -> Any:
    group = args.group
    use_undo = not args.no_undo

    if group == "doc":
        act = args.action
        if act == "info":
            return acad_ops.doc_info(conn)
        if act == "list":
            return acad_ops.doc_list(conn)
        if act == "activate":
            return acad_ops.doc_activate(conn)
        if act == "new":
            return acad_ops.doc_new(conn, template=args.template)
        if act == "open":
            return acad_ops.doc_open(conn, path=args.path, read_only=args.read_only)
        if act == "save":
            return acad_ops.doc_save(conn)
        if act == "save-as":
            return acad_ops.doc_save_as(conn, path=args.path)
        if act == "close":
            return acad_ops.doc_close(conn, save=args.save)
        if act == "zoom":
            return acad_ops.doc_zoom(conn, mode=args.mode, min_pt=args.min_pt, max_pt=args.max_pt)
        if act == "regen":
            return acad_ops.doc_regen(conn, viewport=args.viewport)
        if act == "export-pdf":
            return acad_ops.doc_export_pdf(
                conn,
                output_path=args.output,
                plotter=args.plotter,
                paper_size=args.paper_size,
                style_sheet=args.style_sheet,
            )

    if group == "draw":
        act = args.action
        with undo_group(conn.doc, enabled=use_undo):
            if act == "line":
                return acad_ops.draw_line(
                    conn, args.start, args.end, layer=args.layer, color=args.color, linetype=args.linetype, space=args.space
                )
            if act == "polyline":
                return acad_ops.draw_polyline(
                    conn,
                    _parse_points_list(args.points),
                    closed=args.closed,
                    layer=args.layer,
                    color=args.color,
                    linetype=args.linetype,
                    width=args.width,
                    space=args.space,
                )
            if act == "rect":
                return acad_ops.draw_rect(
                    conn,
                    args.c1,
                    args.c2,
                    layer=args.layer,
                    color=args.color,
                    linetype=args.linetype,
                    width=args.width,
                    space=args.space,
                )
            if act == "circle":
                return acad_ops.draw_circle(
                    conn, args.center, args.radius, layer=args.layer, color=args.color, linetype=args.linetype, space=args.space
                )
            if act == "arc":
                return acad_ops.draw_arc(
                    conn,
                    args.center,
                    args.radius,
                    args.start_angle,
                    args.end_angle,
                    layer=args.layer,
                    color=args.color,
                    linetype=args.linetype,
                    space=args.space,
                )
            if act == "text":
                return acad_ops.draw_text(
                    conn,
                    args.text,
                    args.pos,
                    height=args.height,
                    rotation=args.rotation,
                    align=args.align,
                    style=args.style,
                    layer=args.layer,
                    color=args.color,
                    space=args.space,
                )
            if act == "mtext":
                return acad_ops.draw_mtext(
                    conn,
                    args.text,
                    args.pos,
                    width=args.width,
                    height=args.height,
                    rotation=args.rotation,
                    layer=args.layer,
                    color=args.color,
                    space=args.space,
                )
            if act == "hatch":
                handles = _parse_csv_list(args.handles) or []
                return acad_ops.draw_hatch(
                    conn,
                    handles,
                    pattern=args.pattern,
                    scale=args.scale,
                    angle=args.angle,
                    associative=not args.non_associative,
                    layer=args.layer,
                    color=args.color,
                    space=args.space,
                )
            if act == "dim":
                return acad_ops.draw_dim(
                    conn,
                    args.dim_type,
                    args.p1,
                    args.p2,
                    text_pos=args.text_pos,
                    angle=args.angle,
                    leader_len=args.leader_len,
                    text_override=args.text_override,
                    text_height=args.text_height,
                    arrow_size=args.arrow_size,
                    precision=args.precision,
                    layer=args.layer,
                    color=args.color,
                    space=args.space,
                )

    if group == "layer":
        act = args.action
        if act == "list":
            return acad_ops.layer_list(conn)
        with undo_group(conn.doc, enabled=use_undo):
            if act == "ensure":
                return acad_ops.layer_ensure(
                    conn,
                    args.name,
                    color=args.color,
                    linetype=args.linetype,
                    on=args.on,
                    freeze=args.freeze,
                    lock=args.lock,
                    lineweight=args.lineweight,
                )
            if act == "update":
                return acad_ops.layer_update(
                    conn,
                    args.name,
                    color=args.color,
                    linetype=args.linetype,
                    on=args.on,
                    freeze=args.freeze,
                    lock=args.lock,
                    lineweight=args.lineweight,
                )
            if act == "set-current":
                return acad_ops.layer_set_current(conn, args.name)

    if group == "query":
        return acad_ops.query_entities(
            conn,
            layer=args.layer,
            entity_type=args.entity_type,
            handles=_parse_csv_list(args.handles),
            text_contains=args.text_contains,
            space=args.space,
            limit=args.limit,
            csv_path=args.csv,
        )

    if group == "stats":
        return acad_ops.entity_stats(
            conn,
            layer=args.layer,
            entity_type=args.entity_type,
            space=args.space,
            csv_path=args.csv,
        )

    if group == "modify":
        with undo_group(conn.doc, enabled=use_undo):
            return acad_ops.modify_entities(
                conn,
                action=args.action,
                handles=_parse_csv_list(args.handles),
                layer=args.layer,
                entity_type=args.entity_type,
                text_contains=args.text_contains,
                space=args.space,
                new_layer=args.new_layer,
                color=args.color,
                linetype=args.linetype,
                offset=args.offset,
                base=args.base if args.base is not None else (0.0, 0.0, 0.0),
                factor=args.factor,
                angle=args.angle,
                text=args.text,
            )

    if group == "block":
        act = args.action
        if act == "list":
            return acad_ops.block_list(conn, include_system=args.include_system)
        if act == "attrs":
            return acad_ops.block_attrs(conn, args.handle)
        if act == "bom":
            return acad_ops.block_bom(conn, layer=args.layer, space=args.space, csv_path=args.csv)
        with undo_group(conn.doc, enabled=use_undo):
            if act == "insert":
                return acad_ops.block_insert(
                    conn,
                    name=args.name,
                    position=args.pos,
                    xscale=args.xscale,
                    yscale=args.yscale,
                    zscale=args.zscale,
                    rotation=args.rotation,
                    layer=args.layer,
                    attrs=_parse_json_obj(args.attrs),
                    space=args.space,
                )
            if act == "set-attr":
                return acad_ops.block_set_attr(conn, args.handle, args.tag, args.value)

    if group == "cmd":
        return acad_ops.send_command(conn, args.command, raw=args.raw)

    if group == "batch":
        ops = _load_batch_payload(args)
        return acad_ops.run_batch(
            conn,
            ops,
            continue_on_error=args.continue_on_error,
            use_undo=use_undo,
        )

    raise CADOperationError(f"Unsupported command group: {group}")


def _emit(payload: Dict[str, Any], pretty: bool = False) -> None:
    if pretty:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(json.dumps(payload, ensure_ascii=False))


def _collect_value_flags(parser: argparse.ArgumentParser) -> Set[str]:
    """Recursively collect all option strings that take a value across subparsers."""
    flags: Set[str] = set()
    for action in parser._actions:
        if isinstance(action, argparse._SubParsersAction):
            for subparser in action.choices.values():
                flags.update(_collect_value_flags(subparser))
        elif action.option_strings and action.nargs != 0:
            flags.update(action.option_strings)
    return flags


def _preprocess_argv(
    argv: Sequence[str],
    value_flags: Set[str] | None = None,
) -> List[str]:
    """Hoist global flags before subcommands and bind leading-dash values cleanly.

    Binding ``--flag -val`` into ``--flag=-val`` prevents ``argparse`` from
    misinterpreting AutoCAD commands (e.g. ``-PURGE``, ``-LAYER``), negative
    coordinates, or dash-prefixed text as unknown CLI options, and avoids
    accidentally hoisting text values such as ``--pretty``.
    """
    global_value_flags = {"--progid", "--doc"}
    global_bool_flags = {"--launch", "--no-undo", "--pretty"}
    sub_value_flags = (value_flags or set()) - global_value_flags

    hoisted: List[str] = []
    rest: List[str] = []
    i = 0
    items = list(argv)
    while i < len(items):
        tok = items[i]
        if tok == "--":
            rest.extend(items[i:])
            break
        if tok in global_bool_flags:
            hoisted.append(tok)
            i += 1
        elif tok in global_value_flags and i + 1 < len(items):
            val = items[i + 1]
            if val.startswith("-"):
                hoisted.append(f"{tok}={val}")
            else:
                hoisted.extend([tok, val])
            i += 2
        elif any(tok.startswith(f + "=") for f in global_value_flags):
            hoisted.append(tok)
            i += 1
        elif tok in sub_value_flags and i + 1 < len(items):
            val = items[i + 1]
            if val.startswith("-"):
                rest.append(f"{tok}={val}")
            else:
                rest.extend([tok, val])
            i += 2
        else:
            rest.append(tok)
            i += 1
    return hoisted + rest


def main(
    argv: Sequence[str] | None = None,
    conn: CADConnection | None = None,
    connector: Callable[..., CADConnection] = connect_cad,
) -> int:
    """Entry point for CLI execution. Returns process exit code (0 or 1)."""
    parser = build_parser()
    raw_argv = list(sys.argv[1:] if argv is None else argv)
    pretty = "--pretty" in raw_argv
    try:
        processed = _preprocess_argv(raw_argv, value_flags=_collect_value_flags(parser))
        args = parser.parse_args(processed)
        pretty = bool(args.pretty)
        active_conn = conn
        if active_conn is None:
            active_conn = connector(
                progid=args.progid,
                launch=args.launch,
                doc_name=args.doc,
            )
        data = _dispatch(args, active_conn)
        _emit({"ok": True, "data": data}, pretty=pretty)
        return 0
    except AutoCADError as exc:
        _emit(
            {"ok": False, "error": {"type": type(exc).__name__, "message": str(exc)}},
            pretty=pretty,
        )
        return 1
    except Exception as exc:
        _emit(
            {"ok": False, "error": {"type": type(exc).__name__, "message": str(exc)}},
            pretty=pretty,
        )
        return 1


if __name__ == "__main__":
    sys.exit(main())
