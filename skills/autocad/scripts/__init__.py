"""AutoCAD / ZWCAD / GstarCAD Windows COM automation scripts."""

from __future__ import annotations

try:
    from .autocad_com import (
        AutoCADError,
        CADConnection,
        CADConnectionError,
        CADOperationError,
        DEFAULT_PROGIDS,
        com_retry,
        connect_cad,
        obj_array,
        pt3d,
        pts2d,
        undo_group,
    )
    from . import acad_ops
except ImportError:
    from autocad_com import (  # type: ignore[no-redef]
        AutoCADError,
        CADConnection,
        CADConnectionError,
        CADOperationError,
        DEFAULT_PROGIDS,
        com_retry,
        connect_cad,
        obj_array,
        pt3d,
        pts2d,
        undo_group,
    )
    import acad_ops  # type: ignore[no-redef]

__all__ = [
    "AutoCADError",
    "CADConnection",
    "CADConnectionError",
    "CADOperationError",
    "DEFAULT_PROGIDS",
    "acad_ops",
    "com_retry",
    "connect_cad",
    "obj_array",
    "pt3d",
    "pts2d",
    "undo_group",
]
