"""Example: use autocad_com and acad_ops directly from Python.

Run on Windows with an open AutoCAD / ZWCAD / GstarCAD drawing:
    python skills/autocad/examples/custom_script.py
"""

from __future__ import annotations

from pathlib import Path
import sys

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import acad_ops  # noqa: E402
from autocad_com import connect_cad, undo_group  # noqa: E402


def main() -> None:
    conn = connect_cad(launch=False)
    print("Connected:", acad_ops.doc_info(conn))

    with undo_group(conn.doc):
        acad_ops.layer_ensure(conn, "DEMO-GEOM", color=4)
        acad_ops.draw_rect(conn, (0, 0), (1000, 600), layer="DEMO-GEOM")
        acad_ops.draw_circle(conn, (500, 300), radius=150, layer="DEMO-GEOM")
        acad_ops.draw_text(conn, "DEMO PART", (360, 280), height=40, layer="DEMO-GEOM")
        acad_ops.doc_zoom(conn, mode="extents")

    stats = acad_ops.entity_stats(conn, layer="DEMO-GEOM")
    print("DEMO-GEOM stats:", stats)


if __name__ == "__main__":
    main()
