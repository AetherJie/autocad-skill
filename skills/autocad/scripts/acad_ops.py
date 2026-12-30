"""High-level 2D AutoCAD / ZWCAD / GstarCAD COM automation operations.

Every function accepts a :class:`CADConnection` and returns plain
JSON-serializable dictionaries or lists.
"""

from __future__ import annotations

import csv
import math
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Mapping, Sequence, Tuple

try:
    from .autocad_com import (
        CADConnection,
        CADOperationError,
        com_retry,
        normalize_point3d,
        obj_array,
        pt3d,
        pts2d,
        undo_group,
    )
except ImportError:
    from autocad_com import (  # type: ignore[no-redef]
        CADConnection,
        CADOperationError,
        com_retry,
        normalize_point3d,
        obj_array,
        pt3d,
        pts2d,
        undo_group,
    )

DEFAULT_PDF_PLOTTERS: Tuple[str, ...] = (
    "DWG To PDF.pc3",
    "AutoCAD PDF (General Documentation).pc3",
    "ZWCAD PDF(General Documentation).pc3",
    "GstarCAD PDF.pc3",
)

# Common friendly aliases -> ObjectName substrings/exact values
_TYPE_ALIASES: Dict[str, str] = {
    "line": "acdbline",
    "polyline": "acdbpolyline",
    "lwpolyline": "acdbpolyline",
    "poly": "acdbpolyline",
    "circle": "acdbcircle",
    "arc": "acdbarc",
    "text": "acdbtext",
    "mtext": "acdbmtext",
    "hatch": "acdbhatch",
    "block": "acdbblockreference",
    "blockref": "acdbblockreference",
    "insert": "acdbblockreference",
    "dimension": "dimension",
    "dim": "dimension",
}


def _safe_getattr(obj: Any, attr: str, default: Any = None) -> Any:
    try:
        return com_retry(lambda: getattr(obj, attr))
    except Exception:
        return default


def _to_list(val: Any) -> list[float] | None:
    if val is None:
        return None
    try:
        return [round(float(v), 6) for v in val]
    except Exception:
        return None


def _entity_summary(entity: Any) -> Dict[str, Any]:
    """Extract a safe, JSON-serializable summary of a COM entity."""
    obj_name = str(_safe_getattr(entity, "ObjectName", "Unknown"))
    info: Dict[str, Any] = {
        "handle": str(_safe_getattr(entity, "Handle", "")),
        "type": obj_name,
        "layer": str(_safe_getattr(entity, "Layer", "")),
        "color": _safe_getattr(entity, "Color", None),
        "linetype": str(_safe_getattr(entity, "Linetype", "")),
    }

    length = _safe_getattr(entity, "Length", None)
    if not isinstance(length, (int, float)):
        # AutoCAD exposes Circumference for AcDbCircle and ArcLength for AcDbArc
        length = _safe_getattr(entity, "Circumference", None)
    if not isinstance(length, (int, float)):
        length = _safe_getattr(entity, "ArcLength", None)
    if isinstance(length, (int, float)):
        info["length"] = round(float(length), 6)

    area = _safe_getattr(entity, "Area", None)
    if isinstance(area, (int, float)):
        info["area"] = round(float(area), 6)

    radius = _safe_getattr(entity, "Radius", None)
    if isinstance(radius, (int, float)):
        info["radius"] = round(float(radius), 6)

    text_val = _safe_getattr(entity, "TextString", None)
    if text_val is not None:
        info["text"] = str(text_val)

    lower = obj_name.lower()
    if "blockreference" in lower:
        eff_name = _safe_getattr(entity, "EffectiveName", None)
        name = eff_name if eff_name else _safe_getattr(entity, "Name", "")
        info["block_name"] = str(name)

    try:
        min_pt, max_pt = com_retry(lambda: entity.GetBoundingBox())
        info["bounds"] = {
            "min": _to_list(min_pt),
            "max": _to_list(max_pt),
        }
    except Exception:
        pass

    return info


def _find_entity_by_handle(conn: CADConnection, handle: str) -> Any:
    try:
        return com_retry(lambda: conn.doc.HandleToObject(str(handle)))
    except Exception as exc:
        raise CADOperationError(f"Entity handle not found: {handle} ({exc})") from exc


_BUILTIN_LINETYPES = frozenset({"bylayer", "byblock", "continuous"})

_TEXT_ALIGNMENTS: Dict[str, int] = {
    "left": 0,           # acAlignmentLeft
    "center": 1,         # acAlignmentCenter
    "right": 2,          # acAlignmentRight
    "middle": 4,         # acAlignmentMiddle
    "middle-left": 9,    # acAlignmentMiddleLeft
    "middle-center": 10, # acAlignmentMiddleCenter
    "middle-right": 11,  # acAlignmentMiddleRight
}


def _ensure_linetype(conn: CADConnection, linetype: str) -> str:
    """Ensure *linetype* is loaded in the active document, loading from .lin files if needed."""
    lt_name = str(linetype).strip()
    if not lt_name or lt_name.lower() in _BUILTIN_LINETYPES:
        return lt_name
    linetypes = _safe_getattr(conn.doc, "Linetypes", None)
    if linetypes is None:
        return lt_name
    for item in _iter_space(linetypes):
        existing = str(_safe_getattr(item, "Name", ""))
        if existing.lower() == lt_name.lower():
            return existing
    for lin_file in ("acadiso.lin", "acad.lin", "zwcadiso.lin", "zwcad.lin"):
        try:
            com_retry(lambda f=lin_file: linetypes.Load(lt_name, f))
            return lt_name
        except Exception:
            continue
    return lt_name


def _apply_entity_props(
    entity: Any,
    conn: CADConnection,
    layer: str | None = None,
    color: int | None = None,
    linetype: str | None = None,
) -> None:
    if layer:
        layer_ensure(conn, layer)
        com_retry(lambda: setattr(entity, "Layer", layer))
    if color is not None:
        com_retry(lambda: setattr(entity, "Color", int(color)))
    if linetype:
        resolved_lt = _ensure_linetype(conn, linetype)
        com_retry(lambda: setattr(entity, "Linetype", resolved_lt))


def _write_csv(path: str | Path, rows: Sequence[Mapping[str, Any]], fieldnames: Sequence[str] | None = None) -> str:
    out_path = Path(path).expanduser().resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if fieldnames is None:
        keys: list[str] = []
        for row in rows:
            for k in row.keys():
                if k not in keys:
                    keys.append(k)
        fieldnames = keys
    with out_path.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(fieldnames), extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            flat: Dict[str, Any] = {}
            for k in fieldnames:
                v = row.get(k, "")
                if isinstance(v, (dict, list, tuple)):
                    flat[k] = str(v)
                else:
                    flat[k] = v
            writer.writerow(flat)
    return str(out_path)


def _iter_space(container: Any) -> List[Any]:
    count = int(com_retry(lambda: container.Count))
    return [com_retry(lambda i=idx: container.Item(i)) for idx in range(count)]


def _matches_type(obj_name: str, expected: str | None) -> bool:
    if not expected:
        return True
    norm_obj = obj_name.lower()
    norm_exp = expected.strip().lower()
    mapped = _TYPE_ALIASES.get(norm_exp, norm_exp)
    if mapped == "dimension":
        return "dimension" in norm_obj
    return norm_obj == mapped or mapped in norm_obj


def _filter_entities(
    conn: CADConnection,
    layer: str | None = None,
    entity_type: str | None = None,
    handles: Sequence[str] | None = None,
    text_contains: str | None = None,
    space: str = "model",
) -> List[Any]:
    if handles:
        entities = [_find_entity_by_handle(conn, h) for h in handles]
    else:
        container = conn.get_space(space)
        entities = _iter_space(container)

    results: List[Any] = []
    target_layer = layer.lower() if layer else None
    needle = text_contains.lower() if text_contains else None

    for ent in entities:
        if target_layer is not None:
            ent_layer = str(_safe_getattr(ent, "Layer", "")).lower()
            if ent_layer != target_layer:
                continue
        if entity_type is not None:
            obj_name = str(_safe_getattr(ent, "ObjectName", ""))
            if not _matches_type(obj_name, entity_type):
                continue
        if needle is not None:
            text_val = _safe_getattr(ent, "TextString", None)
            if text_val is None or needle not in str(text_val).lower():
                continue
        results.append(ent)
    return results


# ---------------------------------------------------------------------------
# Layer Operations
# ---------------------------------------------------------------------------

def _layer_info(layer_obj: Any, active_name: str) -> Dict[str, Any]:
    name = str(_safe_getattr(layer_obj, "Name", ""))
    return {
        "name": name,
        "color": _safe_getattr(layer_obj, "color", _safe_getattr(layer_obj, "Color", None)),
        "linetype": str(_safe_getattr(layer_obj, "Linetype", "")),
        "on": bool(_safe_getattr(layer_obj, "LayerOn", True)),
        "freeze": bool(_safe_getattr(layer_obj, "Freeze", False)),
        "lock": bool(_safe_getattr(layer_obj, "Lock", False)),
        "lineweight": _safe_getattr(layer_obj, "Lineweight", None),
        "is_current": name.lower() == active_name.lower(),
    }


def _find_layer(conn: CADConnection, name: str) -> Any | None:
    layers = com_retry(lambda: conn.doc.Layers)
    try:
        return com_retry(lambda: layers.Item(name))
    except Exception:
        count = int(com_retry(lambda: layers.Count))
        target = name.lower()
        for idx in range(count):
            item = com_retry(lambda i=idx: layers.Item(i))
            if str(_safe_getattr(item, "Name", "")).lower() == target:
                return item
        return None


def _apply_layer_props(
    conn: CADConnection,
    layer_obj: Any,
    name: str,
    color: int | None = None,
    linetype: str | None = None,
    on: bool | None = None,
    freeze: bool | None = None,
    lock: bool | None = None,
    lineweight: int | None = None,
) -> None:
    if color is not None:
        def _set_color() -> None:
            if hasattr(layer_obj, "color"):
                layer_obj.color = int(color)
            else:
                layer_obj.Color = int(color)
        com_retry(_set_color)
    if linetype is not None:
        resolved_lt = _ensure_linetype(conn, linetype)
        com_retry(lambda: setattr(layer_obj, "Linetype", resolved_lt))
    if on is not None:
        com_retry(lambda: setattr(layer_obj, "LayerOn", bool(on)))
    if freeze is not None:
        active_name = str(_safe_getattr(conn.doc.ActiveLayer, "Name", ""))
        if freeze and active_name.lower() == name.lower():
            raise CADOperationError(
                f"Cannot freeze the active layer '{name}'. Switch ActiveLayer first."
            )
        com_retry(lambda: setattr(layer_obj, "Freeze", bool(freeze)))
    if lock is not None:
        com_retry(lambda: setattr(layer_obj, "Lock", bool(lock)))
    if lineweight is not None:
        com_retry(lambda: setattr(layer_obj, "Lineweight", int(lineweight)))


def layer_list(conn: CADConnection) -> Dict[str, Any]:
    layers = com_retry(lambda: conn.doc.Layers)
    active_name = str(_safe_getattr(conn.doc.ActiveLayer, "Name", ""))
    items = [_layer_info(lyr, active_name) for lyr in _iter_space(layers)]
    return {"count": len(items), "active": active_name, "layers": items}


def layer_ensure(
    conn: CADConnection,
    name: str,
    color: int | None = None,
    linetype: str | None = None,
    on: bool | None = None,
    freeze: bool | None = None,
    lock: bool | None = None,
    lineweight: int | None = None,
) -> Dict[str, Any]:
    if not name or not name.strip():
        raise CADOperationError("Layer name cannot be empty.")
    layer_obj = _find_layer(conn, name)
    created = False
    if layer_obj is None:
        layers = com_retry(lambda: conn.doc.Layers)
        layer_obj = com_retry(lambda: layers.Add(name))
        created = True
    _apply_layer_props(
        conn,
        layer_obj,
        name=name,
        color=color,
        linetype=linetype,
        on=on,
        freeze=freeze,
        lock=lock,
        lineweight=lineweight,
    )
    active_name = str(_safe_getattr(conn.doc.ActiveLayer, "Name", ""))
    info = _layer_info(layer_obj, active_name)
    info["created"] = created
    return info


def layer_set_current(conn: CADConnection, name: str) -> Dict[str, Any]:
    layer_obj = _find_layer(conn, name)
    if layer_obj is None:
        raise CADOperationError(f"Layer not found: {name}")
    com_retry(lambda: setattr(conn.doc, "ActiveLayer", layer_obj))
    return _layer_info(layer_obj, str(_safe_getattr(layer_obj, "Name", name)))


def layer_update(
    conn: CADConnection,
    name: str,
    color: int | None = None,
    linetype: str | None = None,
    on: bool | None = None,
    freeze: bool | None = None,
    lock: bool | None = None,
    lineweight: int | None = None,
) -> Dict[str, Any]:
    layer_obj = _find_layer(conn, name)
    if layer_obj is None:
        raise CADOperationError(f"Layer not found: {name}")
    _apply_layer_props(
        conn,
        layer_obj,
        name=name,
        color=color,
        linetype=linetype,
        on=on,
        freeze=freeze,
        lock=lock,
        lineweight=lineweight,
    )
    active_name = str(_safe_getattr(conn.doc.ActiveLayer, "Name", ""))
    return _layer_info(layer_obj, active_name)


# ---------------------------------------------------------------------------
# 2D Drawing Operations
# ---------------------------------------------------------------------------

def draw_line(
    conn: CADConnection,
    start: Sequence[float],
    end: Sequence[float],
    layer: str | None = None,
    color: int | None = None,
    linetype: str | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    ms = conn.get_space(space)
    s = normalize_point3d(start)
    e = normalize_point3d(end)
    ent = com_retry(lambda: ms.AddLine(pt3d(*s), pt3d(*e)))
    _apply_entity_props(ent, conn, layer=layer, color=color, linetype=linetype)
    return _entity_summary(ent)


def draw_polyline(
    conn: CADConnection,
    points: Sequence[Sequence[float]],
    closed: bool = False,
    layer: str | None = None,
    color: int | None = None,
    linetype: str | None = None,
    width: float | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    ms = conn.get_space(space)
    ent = com_retry(lambda: ms.AddLightWeightPolyline(pts2d(points)))
    if closed:
        com_retry(lambda: setattr(ent, "Closed", True))
    if width is not None:
        com_retry(lambda: setattr(ent, "ConstantWidth", float(width)))
    _apply_entity_props(ent, conn, layer=layer, color=color, linetype=linetype)
    return _entity_summary(ent)


def draw_rect(
    conn: CADConnection,
    corner1: Sequence[float],
    corner2: Sequence[float],
    layer: str | None = None,
    color: int | None = None,
    linetype: str | None = None,
    width: float | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    x1, y1, _ = normalize_point3d(corner1)
    x2, y2, _ = normalize_point3d(corner2)
    pts = [(x1, y1), (x2, y1), (x2, y2), (x1, y2)]
    return draw_polyline(
        conn,
        pts,
        closed=True,
        layer=layer,
        color=color,
        linetype=linetype,
        width=width,
        space=space,
    )


def draw_circle(
    conn: CADConnection,
    center: Sequence[float],
    radius: float,
    layer: str | None = None,
    color: int | None = None,
    linetype: str | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    if radius <= 0:
        raise CADOperationError(f"Circle radius must be positive, got {radius}.")
    ms = conn.get_space(space)
    c = normalize_point3d(center)
    ent = com_retry(lambda: ms.AddCircle(pt3d(*c), float(radius)))
    _apply_entity_props(ent, conn, layer=layer, color=color, linetype=linetype)
    return _entity_summary(ent)


def draw_arc(
    conn: CADConnection,
    center: Sequence[float],
    radius: float,
    start_angle: float,
    end_angle: float,
    layer: str | None = None,
    color: int | None = None,
    linetype: str | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    if radius <= 0:
        raise CADOperationError(f"Arc radius must be positive, got {radius}.")
    ms = conn.get_space(space)
    c = normalize_point3d(center)
    start_rad = math.radians(float(start_angle))
    end_rad = math.radians(float(end_angle))
    ent = com_retry(lambda: ms.AddArc(pt3d(*c), float(radius), start_rad, end_rad))
    _apply_entity_props(ent, conn, layer=layer, color=color, linetype=linetype)
    return _entity_summary(ent)


def draw_text(
    conn: CADConnection,
    text: str,
    position: Sequence[float],
    height: float = 2.5,
    rotation: float = 0.0,
    align: str | None = None,
    style: str | None = None,
    layer: str | None = None,
    color: int | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    if height <= 0:
        raise CADOperationError(f"Text height must be positive, got {height}.")
    ms = conn.get_space(space)
    pos = normalize_point3d(position)
    pt = pt3d(*pos)
    ent = com_retry(lambda: ms.AddText(str(text), pt, float(height)))
    if style:
        com_retry(lambda: setattr(ent, "StyleName", str(style)))
    if align:
        key = align.strip().lower()
        if key not in _TEXT_ALIGNMENTS:
            raise CADOperationError(
                f"Unsupported text align '{align}'. Expected one of: {', '.join(sorted(_TEXT_ALIGNMENTS))}."
            )
        code = _TEXT_ALIGNMENTS[key]
        com_retry(lambda: setattr(ent, "Alignment", code))
        if code != 0:
            com_retry(lambda: setattr(ent, "TextAlignmentPoint", pt3d(*pos)))
    if rotation:
        com_retry(lambda: setattr(ent, "Rotation", math.radians(float(rotation))))
    _apply_entity_props(ent, conn, layer=layer, color=color)
    return _entity_summary(ent)


def draw_mtext(
    conn: CADConnection,
    text: str,
    position: Sequence[float],
    width: float = 100.0,
    height: float | None = None,
    rotation: float = 0.0,
    layer: str | None = None,
    color: int | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    ms = conn.get_space(space)
    pos = normalize_point3d(position)
    ent = com_retry(lambda: ms.AddMText(pt3d(*pos), float(width), str(text)))
    if height is not None:
        if height <= 0:
            raise CADOperationError(f"MText height must be positive, got {height}.")
        com_retry(lambda: setattr(ent, "Height", float(height)))
    if rotation:
        com_retry(lambda: setattr(ent, "Rotation", math.radians(float(rotation))))
    _apply_entity_props(ent, conn, layer=layer, color=color)
    return _entity_summary(ent)


def draw_hatch(
    conn: CADConnection,
    boundary_handles: Sequence[str],
    pattern: str = "SOLID",
    scale: float = 1.0,
    angle: float = 0.0,
    associative: bool = True,
    layer: str | None = None,
    color: int | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    if not boundary_handles:
        raise CADOperationError("Hatch requires at least one boundary entity handle.")
    ms = conn.get_space(space)
    boundary = [_find_entity_by_handle(conn, h) for h in boundary_handles]
    # acHatchPatternTypePreDefined = 1
    ent = com_retry(lambda: ms.AddHatch(1, str(pattern), bool(associative)))
    if pattern.upper() != "SOLID":
        com_retry(lambda: setattr(ent, "PatternScale", float(scale)))
        com_retry(lambda: setattr(ent, "PatternAngle", math.radians(float(angle))))
    com_retry(lambda: ent.AppendOuterLoop(obj_array(boundary)))
    com_retry(lambda: ent.Evaluate())
    _apply_entity_props(ent, conn, layer=layer, color=color)
    return _entity_summary(ent)


def draw_dim(
    conn: CADConnection,
    dim_type: str,
    p1: Sequence[float],
    p2: Sequence[float],
    text_pos: Sequence[float] | None = None,
    angle: float = 0.0,
    leader_len: float = 10.0,
    text_override: str | None = None,
    text_height: float | None = None,
    arrow_size: float | None = None,
    precision: int | None = None,
    layer: str | None = None,
    color: int | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    ms = conn.get_space(space)
    kind = dim_type.strip().lower()
    pt1 = normalize_point3d(p1)
    pt2 = normalize_point3d(p2)
    tp = normalize_point3d(text_pos) if text_pos is not None else (
        (pt1[0] + pt2[0]) / 2.0,
        (pt1[1] + pt2[1]) / 2.0 + 10.0,
        0.0,
    )

    if kind == "aligned":
        ent = com_retry(lambda: ms.AddDimAligned(pt3d(*pt1), pt3d(*pt2), pt3d(*tp)))
    elif kind in ("linear", "rotated"):
        rad = math.radians(float(angle))
        ent = com_retry(
            lambda: ms.AddDimRotated(pt3d(*pt1), pt3d(*pt2), pt3d(*tp), rad)
        )
    elif kind == "radial":
        ent = com_retry(
            lambda: ms.AddDimRadial(pt3d(*pt1), pt3d(*pt2), float(leader_len))
        )
        if text_pos is not None:
            com_retry(lambda: setattr(ent, "TextPosition", pt3d(*tp)))
    elif kind == "diametric":
        ent = com_retry(
            lambda: ms.AddDimDiametric(pt3d(*pt1), pt3d(*pt2), float(leader_len))
        )
        if text_pos is not None:
            com_retry(lambda: setattr(ent, "TextPosition", pt3d(*tp)))
    else:
        raise CADOperationError(
            f"Unsupported dim_type '{dim_type}'. Expected aligned, linear, rotated, radial, or diametric."
        )

    if text_override is not None:
        com_retry(lambda: setattr(ent, "TextOverride", str(text_override)))
    if text_height is not None:
        com_retry(lambda: setattr(ent, "TextHeight", float(text_height)))
    if arrow_size is not None:
        com_retry(lambda: setattr(ent, "ArrowheadSize", float(arrow_size)))
    if precision is not None:
        com_retry(lambda: setattr(ent, "PrimaryUnitsPrecision", int(precision)))

    _apply_entity_props(ent, conn, layer=layer, color=color)
    return _entity_summary(ent)


# ---------------------------------------------------------------------------
# Query & Statistics
# ---------------------------------------------------------------------------

def query_entities(
    conn: CADConnection,
    layer: str | None = None,
    entity_type: str | None = None,
    handles: Sequence[str] | None = None,
    text_contains: str | None = None,
    space: str = "model",
    limit: int | None = None,
    csv_path: str | None = None,
) -> Dict[str, Any]:
    entities = _filter_entities(
        conn,
        layer=layer,
        entity_type=entity_type,
        handles=handles,
        text_contains=text_contains,
        space=space,
    )
    total_matched = len(entities)
    if limit is not None and limit >= 0:
        entities = entities[:limit]
    summaries = [_entity_summary(e) for e in entities]
    result: Dict[str, Any] = {
        "total_matched": total_matched,
        "returned": len(summaries),
        "entities": summaries,
    }
    if csv_path:
        fieldnames = [
            "handle",
            "type",
            "layer",
            "color",
            "linetype",
            "length",
            "area",
            "radius",
            "text",
            "block_name",
            "bounds",
        ]
        result["csv_path"] = _write_csv(csv_path, summaries, fieldnames=fieldnames)
    return result


def entity_stats(
    conn: CADConnection,
    layer: str | None = None,
    entity_type: str | None = None,
    space: str = "model",
    csv_path: str | None = None,
) -> Dict[str, Any]:
    entities = _filter_entities(
        conn, layer=layer, entity_type=entity_type, space=space
    )
    by_type: Dict[str, int] = {}
    by_layer: Dict[str, int] = {}
    total_length = 0.0
    total_area = 0.0
    rows_for_csv: List[Dict[str, Any]] = []

    for ent in entities:
        summary = _entity_summary(ent)
        t = summary["type"]
        lyr = summary["layer"]
        by_type[t] = by_type.get(t, 0) + 1
        by_layer[lyr] = by_layer.get(lyr, 0) + 1
        if "length" in summary:
            total_length += float(summary["length"])
        if "area" in summary:
            total_area += float(summary["area"])
        rows_for_csv.append(summary)

    result: Dict[str, Any] = {
        "total_count": len(entities),
        "total_length": round(total_length, 6),
        "total_area": round(total_area, 6),
        "by_type": by_type,
        "by_layer": by_layer,
    }
    if csv_path:
        summary_rows = [
            {"group": "type", "name": k, "count": v} for k, v in sorted(by_type.items())
        ] + [
            {"group": "layer", "name": k, "count": v} for k, v in sorted(by_layer.items())
        ]
        result["csv_path"] = _write_csv(
            csv_path, summary_rows, fieldnames=("group", "name", "count")
        )
    return result


# ---------------------------------------------------------------------------
# Entity Modification
# ---------------------------------------------------------------------------

def modify_entities(
    conn: CADConnection,
    action: str,
    handles: Sequence[str] | None = None,
    layer: str | None = None,
    entity_type: str | None = None,
    text_contains: str | None = None,
    space: str = "model",
    **params: Any,
) -> Dict[str, Any]:
    act = action.strip().lower()
    targets = _filter_entities(
        conn,
        layer=layer,
        entity_type=entity_type,
        handles=handles,
        text_contains=text_contains,
        space=space,
    )
    affected_handles: List[str] = []
    created_handles: List[str] = []

    if act == "set-layer":
        new_layer = params.get("new_layer") or params.get("target_layer") or params.get("value")
        if not new_layer:
            raise CADOperationError("set-layer requires 'new_layer'.")
        layer_ensure(conn, str(new_layer))
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: setattr(e, "Layer", str(new_layer)))
    elif act == "set-color":
        color = params.get("color")
        if color is None:
            color = params.get("value")
        if color is None:
            raise CADOperationError("set-color requires 'color'.")
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: setattr(e, "Color", int(color)))
    elif act == "set-linetype":
        linetype = params.get("linetype") or params.get("value")
        if not linetype:
            raise CADOperationError("set-linetype requires 'linetype'.")
        resolved_lt = _ensure_linetype(conn, str(linetype))
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: setattr(e, "Linetype", resolved_lt))
    elif act == "move":
        offset = params.get("offset")
        if offset is None:
            raise CADOperationError("move requires 'offset' [dx, dy, dz].")
        dx, dy, dz = normalize_point3d(offset)
        p_from = pt3d(0.0, 0.0, 0.0)
        p_to = pt3d(dx, dy, dz)
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: e.Move(p_from, p_to))
    elif act == "copy":
        offset = params.get("offset")
        if offset is None:
            raise CADOperationError("copy requires 'offset' [dx, dy, dz].")
        dx, dy, dz = normalize_point3d(offset)
        p_from = pt3d(0.0, 0.0, 0.0)
        p_to = pt3d(dx, dy, dz)
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            copied = com_retry(lambda e=ent: e.Copy())
            com_retry(lambda c=copied: c.Move(p_from, p_to))
            created_handles.append(str(_safe_getattr(copied, "Handle", "")))
    elif act == "scale":
        base = params.get("base", (0.0, 0.0, 0.0))
        factor = params.get("factor")
        if factor is None or float(factor) <= 0:
            raise CADOperationError("scale requires positive 'factor'.")
        bx, by, bz = normalize_point3d(base)
        bp = pt3d(bx, by, bz)
        fac = float(factor)
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: e.ScaleEntity(bp, fac))
    elif act == "rotate":
        base = params.get("base", (0.0, 0.0, 0.0))
        angle = params.get("angle")
        if angle is None:
            raise CADOperationError("rotate requires 'angle' in degrees.")
        bx, by, bz = normalize_point3d(base)
        bp = pt3d(bx, by, bz)
        rad = math.radians(float(angle))
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: e.Rotate(bp, rad))
    elif act == "set-text":
        text = params.get("text")
        if text is None:
            text = params.get("value")
        if text is None:
            raise CADOperationError("set-text requires 'text'.")
        for ent in targets:
            if _safe_getattr(ent, "TextString", None) is None and not hasattr(ent, "TextString"):
                continue
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: setattr(e, "TextString", str(text)))
    elif act == "delete":
        for ent in targets:
            affected_handles.append(str(_safe_getattr(ent, "Handle", "")))
            com_retry(lambda e=ent: e.Delete())
    else:
        raise CADOperationError(
            f"Unsupported modify action '{action}'. Expected set-layer, set-color, "
            "set-linetype, move, copy, scale, rotate, set-text, or delete."
        )

    result: Dict[str, Any] = {
        "action": act,
        "count": len(affected_handles),
        "handles": affected_handles,
    }
    if created_handles:
        result["created_handles"] = created_handles
    return result


# ---------------------------------------------------------------------------
# Block Operations
# ---------------------------------------------------------------------------

def block_list(conn: CADConnection, include_system: bool = False) -> Dict[str, Any]:
    blocks = com_retry(lambda: conn.doc.Blocks)
    items: List[Dict[str, Any]] = []
    for blk in _iter_space(blocks):
        name = str(_safe_getattr(blk, "Name", ""))
        if not include_system and name.startswith("*"):
            continue
        is_layout = bool(_safe_getattr(blk, "IsLayout", False))
        is_xref = bool(_safe_getattr(blk, "IsXRef", False))
        if not include_system and is_layout:
            continue
        items.append(
            {
                "name": name,
                "count": int(_safe_getattr(blk, "Count", 0) or 0),
                "is_layout": is_layout,
                "is_xref": is_xref,
            }
        )
    return {"count": len(items), "blocks": items}


def _read_block_attrs(block_ref: Any) -> Dict[str, str]:
    attrs: Dict[str, str] = {}
    has_attrs = bool(_safe_getattr(block_ref, "HasAttributes", False))
    if not has_attrs:
        return attrs
    raw = com_retry(lambda: block_ref.GetAttributes())
    for att in raw:
        tag = str(_safe_getattr(att, "TagString", ""))
        val = str(_safe_getattr(att, "TextString", ""))
        attrs[tag] = val
    return attrs


def block_insert(
    conn: CADConnection,
    name: str,
    position: Sequence[float],
    xscale: float = 1.0,
    yscale: float = 1.0,
    zscale: float = 1.0,
    rotation: float = 0.0,
    layer: str | None = None,
    attrs: Mapping[str, Any] | None = None,
    space: str = "model",
) -> Dict[str, Any]:
    ms = conn.get_space(space)
    pos = normalize_point3d(position)
    rad = math.radians(float(rotation))
    ent = com_retry(
        lambda: ms.InsertBlock(
            pt3d(*pos), str(name), float(xscale), float(yscale), float(zscale), rad
        )
    )
    _apply_entity_props(ent, conn, layer=layer)
    if attrs:
        raw_attrs = com_retry(lambda: ent.GetAttributes()) if _safe_getattr(ent, "HasAttributes", False) else ()
        wanted = {str(k).upper(): str(v) for k, v in attrs.items()}
        for att in raw_attrs:
            tag = str(_safe_getattr(att, "TagString", "")).upper()
            if tag in wanted:
                com_retry(lambda a=att, v=wanted[tag]: setattr(a, "TextString", v))
    info = _entity_summary(ent)
    info["attributes"] = _read_block_attrs(ent)
    return info


def block_attrs(conn: CADConnection, handle: str) -> Dict[str, Any]:
    ent = _find_entity_by_handle(conn, handle)
    eff_name = _safe_getattr(ent, "EffectiveName", None)
    name = eff_name if eff_name else _safe_getattr(ent, "Name", "")
    return {
        "handle": str(handle),
        "block_name": str(name),
        "attributes": _read_block_attrs(ent),
    }


def block_set_attr(conn: CADConnection, handle: str, tag: str, value: str) -> Dict[str, Any]:
    ent = _find_entity_by_handle(conn, handle)
    if not _safe_getattr(ent, "HasAttributes", False):
        raise CADOperationError(f"Block entity '{handle}' has no attributes.")
    raw_attrs = com_retry(lambda: ent.GetAttributes())
    target = str(tag).upper()
    updated = False
    for att in raw_attrs:
        cur_tag = str(_safe_getattr(att, "TagString", ""))
        if cur_tag.upper() == target:
            com_retry(lambda a=att: setattr(a, "TextString", str(value)))
            updated = True
            break
    if not updated:
        raise CADOperationError(f"Attribute tag '{tag}' not found on block '{handle}'.")
    return {
        "handle": str(handle),
        "tag": tag,
        "value": str(value),
        "attributes": _read_block_attrs(ent),
    }


def block_bom(
    conn: CADConnection,
    layer: str | None = None,
    space: str = "model",
    csv_path: str | None = None,
) -> Dict[str, Any]:
    entities = _filter_entities(
        conn, layer=layer, entity_type="AcDbBlockReference", space=space
    )
    groups: Dict[Tuple[str, str, Tuple[Tuple[str, str], ...]], int] = {}
    for ent in entities:
        eff_name = _safe_getattr(ent, "EffectiveName", None)
        blk_name = str(eff_name if eff_name else _safe_getattr(ent, "Name", ""))
        ent_layer = str(_safe_getattr(ent, "Layer", ""))
        attrs = _read_block_attrs(ent)
        key = (blk_name, ent_layer, tuple(sorted(attrs.items())))
        groups[key] = groups.get(key, 0) + 1

    rows: List[Dict[str, Any]] = []
    for (blk_name, ent_layer, attr_items), count in sorted(groups.items()):
        rows.append(
            {
                "block_name": blk_name,
                "layer": ent_layer,
                "count": count,
                "attributes": dict(attr_items),
            }
        )

    result: Dict[str, Any] = {
        "total_instances": len(entities),
        "unique_entries": len(rows),
        "items": rows,
    }
    if csv_path:
        result["csv_path"] = _write_csv(
            csv_path, rows, fieldnames=("block_name", "layer", "count", "attributes")
        )
    return result


# ---------------------------------------------------------------------------
# Document, View, PDF & Command Operations
# ---------------------------------------------------------------------------

def doc_info(conn: CADConnection) -> Dict[str, Any]:
    doc = conn.doc
    ms_count = int(_safe_getattr(conn.model_space, "Count", 0) or 0)
    ps_count = int(_safe_getattr(conn.paper_space, "Count", 0) or 0)
    return {
        "progid": conn.progid,
        "app_name": conn.app_name,
        "version": conn.version,
        "name": str(_safe_getattr(doc, "Name", "")),
        "full_name": str(_safe_getattr(doc, "FullName", "")),
        "path": str(_safe_getattr(doc, "Path", "")),
        "saved": bool(_safe_getattr(doc, "Saved", True)),
        "read_only": bool(_safe_getattr(doc, "ReadOnly", False)),
        "active_layer": str(_safe_getattr(_safe_getattr(doc, "ActiveLayer", None), "Name", "")),
        "model_space_count": ms_count,
        "paper_space_count": ps_count,
    }


def doc_list(conn: CADConnection) -> Dict[str, Any]:
    docs = com_retry(lambda: conn.app.Documents)
    active_full = str(_safe_getattr(conn.doc, "FullName", "")).lower()
    active_name = str(_safe_getattr(conn.doc, "Name", "")).lower()
    items: List[Dict[str, Any]] = []
    for d in _iter_space(docs):
        name = str(_safe_getattr(d, "Name", ""))
        full_name = str(_safe_getattr(d, "FullName", ""))
        if active_full and full_name:
            is_active = full_name.lower() == active_full
        else:
            is_active = name.lower() == active_name and not (active_full or full_name)
        items.append(
            {
                "name": name,
                "full_name": full_name,
                "saved": bool(_safe_getattr(d, "Saved", True)),
                "read_only": bool(_safe_getattr(d, "ReadOnly", False)),
                "is_active": is_active,
            }
        )
    return {"count": len(items), "documents": items}


def doc_activate(conn: CADConnection) -> Dict[str, Any]:
    com_retry(lambda: conn.doc.Activate())
    return doc_info(conn)


def doc_new(conn: CADConnection, template: str | None = None) -> Dict[str, Any]:
    docs = com_retry(lambda: conn.app.Documents)
    if template:
        new_doc = com_retry(lambda: docs.Add(str(template)))
    else:
        new_doc = com_retry(lambda: docs.Add())
    conn.doc = new_doc
    return doc_info(conn)


def doc_open(conn: CADConnection, path: str, read_only: bool = False) -> Dict[str, Any]:
    abs_path = str(Path(path).expanduser().resolve())
    docs = com_retry(lambda: conn.app.Documents)
    opened = com_retry(lambda: docs.Open(abs_path, bool(read_only)))
    conn.doc = opened
    return doc_info(conn)


def doc_save(conn: CADConnection) -> Dict[str, Any]:
    name = str(_safe_getattr(conn.doc, "Name", ""))
    full_name = str(_safe_getattr(conn.doc, "FullName", ""))
    if bool(_safe_getattr(conn.doc, "ReadOnly", False)):
        raise CADOperationError(
            f"Document '{full_name or name}' is read-only. Use 'doc save-as --path <dwg>' to save a writable copy."
        )
    if not full_name:
        raise CADOperationError(
            f"Document '{name}' has not been saved yet. Use 'doc save-as --path <dwg>' first."
        )
    com_retry(lambda: conn.doc.Save())
    return {
        "name": name,
        "full_name": full_name,
        "saved": True,
    }


def doc_save_as(conn: CADConnection, path: str) -> Dict[str, Any]:
    abs_path = str(Path(path).expanduser().resolve())
    Path(abs_path).parent.mkdir(parents=True, exist_ok=True)
    com_retry(lambda: conn.doc.SaveAs(abs_path))
    return {
        "name": str(_safe_getattr(conn.doc, "Name", "")),
        "full_name": abs_path,
        "saved": True,
    }


def doc_close(conn: CADConnection, save: bool = False) -> Dict[str, Any]:
    name = str(_safe_getattr(conn.doc, "Name", ""))
    com_retry(lambda: conn.doc.Close(bool(save)))
    return {"closed": name, "saved": bool(save)}


def doc_zoom(
    conn: CADConnection,
    mode: str = "extents",
    min_pt: Sequence[float] | None = None,
    max_pt: Sequence[float] | None = None,
) -> Dict[str, Any]:
    m = mode.strip().lower()
    if m == "extents":
        com_retry(lambda: conn.app.ZoomExtents())
    elif m == "all":
        com_retry(lambda: conn.app.ZoomAll())
    elif m == "previous":
        com_retry(lambda: conn.app.ZoomPrevious())
    elif m == "window":
        if min_pt is None or max_pt is None:
            raise CADOperationError("zoom window requires min_pt and max_pt.")
        p1 = normalize_point3d(min_pt)
        p2 = normalize_point3d(max_pt)
        com_retry(lambda: conn.app.ZoomWindow(pt3d(*p1), pt3d(*p2)))
    else:
        raise CADOperationError(
            f"Unsupported zoom mode '{mode}'. Expected extents, all, previous, or window."
        )
    return {"zoom": m}


def doc_regen(conn: CADConnection, viewport: str = "active") -> Dict[str, Any]:
    # acActiveViewport = 0, acAllViewports = 1
    vp = 1 if viewport.strip().lower() == "all" else 0
    com_retry(lambda: conn.doc.Regen(vp))
    return {"regen": "all" if vp == 1 else "active"}


def doc_export_pdf(
    conn: CADConnection,
    output_path: str,
    plotter: str | None = None,
    paper_size: str | None = None,
    style_sheet: str | None = None,
) -> Dict[str, Any]:
    abs_out = Path(output_path).expanduser().resolve()
    abs_out.parent.mkdir(parents=True, exist_ok=True)
    layout = com_retry(lambda: conn.doc.ActiveLayout)

    plotters = (plotter,) if plotter else DEFAULT_PDF_PLOTTERS
    chosen_plotter: str | None = None
    last_err: Exception | None = None
    for candidate in plotters:
        try:
            com_retry(lambda p=candidate: setattr(layout, "ConfigName", p))
            try:
                com_retry(lambda: layout.RefreshPlotDeviceInfo())
            except Exception:
                pass
            chosen_plotter = candidate
            break
        except Exception as exc:
            last_err = exc
    if chosen_plotter is None:
        raise CADOperationError(
            f"Could not configure PDF plotter (tried: {', '.join(plotters)}): {last_err}"
        )

    if paper_size:
        com_retry(lambda: setattr(layout, "CanonicalMediaName", str(paper_size)))
    if style_sheet:
        com_retry(lambda: setattr(layout, "StyleSheet", str(style_sheet)))

    # Configure extents + center + fit-to-paper
    try:
        com_retry(lambda: setattr(layout, "PlotType", 1))  # acExtents
        com_retry(lambda: setattr(layout, "CenterPlot", True))
        com_retry(lambda: setattr(layout, "UseStandardScale", True))
        com_retry(lambda: setattr(layout, "StandardScale", 0))  # acScaleToFit
    except Exception:
        pass

    plot = com_retry(lambda: conn.doc.Plot)
    try:
        com_retry(lambda: setattr(plot, "QuietErrorMode", True))
    except Exception:
        pass

    # Force synchronous plotting when AutoCAD has BACKGROUNDPLOT enabled
    old_bg_plot = None
    try:
        old_bg_plot = com_retry(lambda: conn.doc.GetVariable("BACKGROUNDPLOT"))
        if old_bg_plot != 0:
            com_retry(lambda: conn.doc.SetVariable("BACKGROUNDPLOT", 0))
    except Exception:
        old_bg_plot = None

    try:
        ok = com_retry(lambda: plot.PlotToFile(str(abs_out), chosen_plotter))
    finally:
        if old_bg_plot is not None and old_bg_plot != 0:
            try:
                com_retry(lambda: conn.doc.SetVariable("BACKGROUNDPLOT", old_bg_plot))
            except Exception:
                pass

    if ok is False:
        raise CADOperationError(f"PlotToFile returned False for '{abs_out}'.")
    if not abs_out.exists():
        raise CADOperationError(
            f"PlotToFile completed but output file was not created: '{abs_out}'."
        )

    return {
        "output_path": str(abs_out),
        "plotter": chosen_plotter,
        "paper_size": paper_size,
    }


def send_command(conn: CADConnection, command: str, raw: bool = False) -> Dict[str, Any]:
    payload = str(command)
    if not raw and not payload.endswith(("\n", "\r", " ")):
        payload += "\n"
    com_retry(lambda: conn.doc.SendCommand(payload))
    return {"sent": payload}


# ---------------------------------------------------------------------------
# Batch Executor
# ---------------------------------------------------------------------------

def _resolve_refs(value: Any, refs: Mapping[str, str]) -> Any:
    """Recursively replace ``"$0"``-style placeholders with earlier entity handles."""
    if isinstance(value, str) and value in refs:
        return refs[value]
    if isinstance(value, list):
        return [_resolve_refs(v, refs) for v in value]
    if isinstance(value, tuple):
        return [_resolve_refs(v, refs) for v in value]
    if isinstance(value, dict):
        return {k: _resolve_refs(v, refs) for k, v in value.items()}
    return value


_BATCH_DISPATCH: Dict[str, Callable[..., Dict[str, Any]]] = {
    "draw.line": draw_line,
    "draw.polyline": draw_polyline,
    "draw.rect": draw_rect,
    "draw.circle": draw_circle,
    "draw.arc": draw_arc,
    "draw.text": draw_text,
    "draw.mtext": draw_mtext,
    "draw.hatch": draw_hatch,
    "draw.dim": draw_dim,
    "layer.list": layer_list,
    "layer.ensure": layer_ensure,
    "layer.set_current": layer_set_current,
    "layer.update": layer_update,
    "query": query_entities,
    "stats": entity_stats,
    "modify": modify_entities,
    "block.list": block_list,
    "block.insert": block_insert,
    "block.attrs": block_attrs,
    "block.set_attr": block_set_attr,
    "block.bom": block_bom,
    "doc.info": doc_info,
    "doc.list": doc_list,
    "doc.activate": doc_activate,
    "doc.new": doc_new,
    "doc.open": doc_open,
    "doc.save": doc_save,
    "doc.save_as": doc_save_as,
    "doc.close": doc_close,
    "doc.zoom": doc_zoom,
    "doc.regen": doc_regen,
    "doc.export_pdf": doc_export_pdf,
    "cmd.send": send_command,
}


_BATCH_PARAM_ALIASES: Dict[str, Dict[str, str]] = {
    "draw.rect": {"c1": "corner1", "c2": "corner2"},
    "draw.text": {"pos": "position"},
    "draw.mtext": {"pos": "position"},
    "draw.hatch": {"handles": "boundary_handles"},
    "draw.dim": {"type": "dim_type"},
    "query": {"type": "entity_type", "csv": "csv_path"},
    "stats": {"type": "entity_type", "csv": "csv_path"},
    "modify": {"type": "entity_type"},
    "block.insert": {"pos": "position"},
    "block.bom": {"csv": "csv_path"},
    "doc.export_pdf": {"output": "output_path"},
    "doc.zoom": {"min": "min_pt", "max": "max_pt"},
}


def _normalize_batch_kwargs(op_name: str, raw_kwargs: Mapping[str, Any]) -> Dict[str, Any]:
    """Normalize hyphenated keys and CLI-style aliases to canonical Python kwargs."""
    normalized: Dict[str, Any] = {}
    for k, v in raw_kwargs.items():
        key = str(k).replace("-", "_")
        if key in normalized:
            raise CADOperationError(
                f"Duplicate parameter '{key}' in batch op '{op_name}'."
            )
        normalized[key] = v

    aliases = _BATCH_PARAM_ALIASES.get(op_name)
    if aliases:
        for alias, canonical in aliases.items():
            if alias in normalized:
                if canonical in normalized:
                    raise CADOperationError(
                        f"Conflicting parameters '{alias}' and '{canonical}' in batch op '{op_name}'."
                    )
                normalized[canonical] = normalized.pop(alias)
    return normalized


def run_batch(
    conn: CADConnection,
    operations: Sequence[Mapping[str, Any]],
    continue_on_error: bool = False,
    use_undo: bool = True,
) -> Dict[str, Any]:
    """Execute a sequence of operation dicts inside a single UndoMark.

    Each step's created entity handle (if present) is stored under ``"$<index>"``
    (and optional ``"id": "my_name"`` -> ``"$my_name"``) so later operations such
    as ``draw.hatch`` can reference it.
    """
    if not isinstance(operations, Sequence) or isinstance(operations, (str, bytes)):
        raise CADOperationError("Batch payload must be a JSON array of operations.")

    results: List[Dict[str, Any]] = []
    refs: Dict[str, str] = {}
    errors = 0

    with undo_group(conn.doc, enabled=use_undo):
        for idx, raw_step in enumerate(operations):
            if not isinstance(raw_step, Mapping) or "op" not in raw_step:
                err_msg = f"Step {idx} must be an object containing an 'op' field."
                if not continue_on_error:
                    raise CADOperationError(err_msg)
                errors += 1
                results.append({"index": idx, "ok": False, "error": err_msg})
                continue

            op_name = str(raw_step["op"])
            step_id = raw_step.get("id")
            fn = _BATCH_DISPATCH.get(op_name)
            if fn is None:
                err_msg = f"Unknown batch op '{op_name}' at step {idx}."
                if not continue_on_error:
                    raise CADOperationError(err_msg)
                errors += 1
                results.append({"index": idx, "op": op_name, "ok": False, "error": err_msg})
                continue

            try:
                raw_kwargs = {
                    k: _resolve_refs(v, refs)
                    for k, v in raw_step.items()
                    if k not in ("op", "id")
                }
                kwargs = _normalize_batch_kwargs(op_name, raw_kwargs)
                data = fn(conn, **kwargs)
                if isinstance(data, Mapping) and data.get("handle"):
                    handle = str(data["handle"])
                    refs[f"${idx}"] = handle
                    if step_id:
                        refs[f"${step_id}"] = handle
                results.append({"index": idx, "op": op_name, "ok": True, "data": data})
            except Exception as exc:
                errors += 1
                if not continue_on_error:
                    raise CADOperationError(
                        f"Batch step {idx} ({op_name}) failed: {exc}"
                    ) from exc
                results.append(
                    {"index": idx, "op": op_name, "ok": False, "error": str(exc)}
                )

    return {
        "total": len(operations),
        "succeeded": len(operations) - errors,
        "failed": errors,
        "refs": refs,
        "results": results,
    }
