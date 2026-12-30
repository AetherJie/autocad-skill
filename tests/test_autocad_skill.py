"""Unit tests for autocad-skill using pure in-memory COM fakes.

Runs cleanly on Linux, macOS, and Windows without AutoCAD or pywin32.
"""

from __future__ import annotations

import csv
import io
import json
import math
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "skills" / "autocad" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import acad_cli  # noqa: E402
import acad_ops  # noqa: E402
from autocad_com import (  # noqa: E402
    CADConnection,
    CADConnectionError,
    CADOperationError,
    RPC_E_CALL_REJECTED,
    com_retry,
    connect_cad,
    undo_group,
)


# ---------------------------------------------------------------------------
# In-memory COM fakes
# ---------------------------------------------------------------------------

class FakeComError(Exception):
    def __init__(self, hresult: int, message: str = "COM error") -> None:
        super().__init__(hresult, message)
        self.hresult = hresult


class FakeAttribute:
    def __init__(self, tag: str, value: str) -> None:
        self.TagString = tag
        self.TextString = value


class FakeEntity:
    def __init__(
        self,
        handle: str,
        object_name: str,
        space: "FakeSpace",
        layer: str = "0",
        color: int = 256,
        linetype: str = "ByLayer",
        **kwargs,
    ) -> None:
        self.Handle = handle
        self.ObjectName = object_name
        self._space = space
        self.Layer = layer
        self.Color = color
        self.Linetype = linetype
        self.deleted = False
        self.moves: list[tuple] = []
        self.scales: list[tuple] = []
        self.rotations: list[tuple] = []
        self.outer_loops: list = []
        self.evaluated = False
        self._attrs: list[FakeAttribute] = kwargs.pop("attrs", [])
        self.HasAttributes = bool(self._attrs)
        self._bounds = kwargs.pop("bounds", ((0.0, 0.0, 0.0), (10.0, 10.0, 0.0)))
        for k, v in kwargs.items():
            setattr(self, k, v)

    def GetBoundingBox(self):
        return self._bounds

    def Move(self, p_from, p_to):
        self.moves.append((p_from, p_to))

    def Copy(self):
        clone = self._space._register(
            self.ObjectName,
            layer=self.Layer,
            color=self.Color,
            linetype=self.Linetype,
        )
        if hasattr(self, "Length"):
            clone.Length = self.Length
        if hasattr(self, "Area"):
            clone.Area = self.Area
        if hasattr(self, "TextString"):
            clone.TextString = self.TextString
        return clone

    def ScaleEntity(self, base, factor):
        self.scales.append((base, factor))

    def Rotate(self, base, angle):
        self.rotations.append((base, angle))

    def Delete(self):
        self.deleted = True
        self._space._remove(self)

    def AppendOuterLoop(self, loop):
        self.outer_loops.append(loop)

    def Evaluate(self):
        self.evaluated = True

    def GetAttributes(self):
        return list(self._attrs)


def _unwrap(val):
    """Extract underlying sequence from a win32com VARIANT if present."""
    return val.value if hasattr(val, "value") and hasattr(val, "varianttype") else val


class FakeSpace:
    def __init__(self, doc: "FakeDocument") -> None:
        self._doc = doc
        self._items: list[FakeEntity] = []

    @property
    def Count(self) -> int:
        return len(self._items)

    def Item(self, idx: int) -> FakeEntity:
        return self._items[idx]

    def _register(self, object_name: str, **kwargs) -> FakeEntity:
        handle = f"H{self._doc._next_handle()}"
        ent = FakeEntity(handle, object_name, self, **kwargs)
        self._items.append(ent)
        self._doc._handles[handle] = ent
        return ent

    def _remove(self, ent: FakeEntity) -> None:
        if ent in self._items:
            self._items.remove(ent)
        self._doc._handles.pop(ent.Handle, None)

    def AddLine(self, start, end):
        s = _unwrap(start)
        e = _unwrap(end)
        length = math.dist(s, e)
        return self._register("AcDbLine", StartPoint=s, EndPoint=e, Length=length)

    def AddLightWeightPolyline(self, flat_pts):
        pts = _unwrap(flat_pts)
        coords = [(pts[i], pts[i + 1]) for i in range(0, len(pts), 2)]
        length = sum(math.dist(coords[i], coords[i + 1]) for i in range(len(coords) - 1))
        ent = self._register("AcDbPolyline", Coordinates=pts, Length=length, Area=0.0, Closed=False)
        return ent

    def AddCircle(self, center, radius):
        return self._register(
            "AcDbCircle",
            Center=center,
            Radius=radius,
            Length=2 * math.pi * radius,
            Area=math.pi * radius * radius,
        )

    def AddArc(self, center, radius, start_rad, end_rad):
        return self._register(
            "AcDbArc",
            Center=center,
            Radius=radius,
            StartAngle=start_rad,
            EndAngle=end_rad,
            Length=radius * abs(end_rad - start_rad),
        )

    def AddText(self, text, pos, height):
        return self._register("AcDbText", TextString=text, InsertionPoint=pos, Height=height, Rotation=0.0)

    def AddMText(self, pos, width, text):
        return self._register("AcDbMText", TextString=text, InsertionPoint=pos, Width=width, Height=2.5, Rotation=0.0)

    def AddHatch(self, pattern_type, pattern_name, associative):
        return self._register(
            "AcDbHatch",
            PatternType=pattern_type,
            PatternName=pattern_name,
            AssociativeHatch=associative,
            Area=100.0,
        )

    def AddDimAligned(self, p1, p2, tp):
        return self._register("AcDbAlignedDimension", p1=p1, p2=p2, text_pos=tp)

    def AddDimRotated(self, p1, p2, tp, angle):
        return self._register("AcDbRotatedDimension", p1=p1, p2=p2, text_pos=tp, angle=angle)

    def AddDimRadial(self, center, chord, leader_len):
        return self._register("AcDbRadialDimension", center=center, chord=chord, leader_len=leader_len)

    def AddDimDiametric(self, chord, far, leader_len):
        return self._register("AcDbDiametricDimension", chord=chord, far=far, leader_len=leader_len)

    def InsertBlock(self, pos, name, xs, ys, zs, rot):
        blk_def = self._doc.Blocks.Item(name)
        attrs = [FakeAttribute(tag, "") for tag in blk_def.attr_tags]
        return self._register(
            "AcDbBlockReference",
            Name=name,
            EffectiveName=name,
            InsertionPoint=pos,
            XScaleFactor=xs,
            YScaleFactor=ys,
            ZScaleFactor=zs,
            Rotation=rot,
            attrs=attrs,
        )


class FakeLayer:
    def __init__(self, name: str, color: int = 7) -> None:
        self.Name = name
        self.color = color
        self.Linetype = "Continuous"
        self.LayerOn = True
        self.Freeze = False
        self.Lock = False
        self.Lineweight = -3


class FakeLayers:
    def __init__(self) -> None:
        self._items: list[FakeLayer] = [FakeLayer("0", 7)]

    @property
    def Count(self) -> int:
        return len(self._items)

    def Item(self, key):
        if isinstance(key, int):
            return self._items[key]
        for lyr in self._items:
            if lyr.Name.lower() == str(key).lower():
                return lyr
        raise KeyError(key)

    def Add(self, name: str) -> FakeLayer:
        lyr = FakeLayer(name)
        self._items.append(lyr)
        return lyr


class FakeBlockDef:
    def __init__(self, name: str, attr_tags: tuple[str, ...] = (), is_layout: bool = False) -> None:
        self.Name = name
        self.attr_tags = attr_tags
        self.IsLayout = is_layout
        self.IsXRef = False
        self.Count = len(attr_tags)


class FakeBlocks:
    def __init__(self) -> None:
        self._items: list[FakeBlockDef] = [
            FakeBlockDef("*Model_Space", is_layout=True),
            FakeBlockDef("DOOR", attr_tags=("ID", "WIDTH")),
            FakeBlockDef("VALVE", attr_tags=("CODE",)),
        ]

    @property
    def Count(self) -> int:
        return len(self._items)

    def Item(self, key):
        if isinstance(key, int):
            return self._items[key]
        for b in self._items:
            if b.Name.lower() == str(key).lower():
                return b
        raise KeyError(key)


class FakeLayout:
    def __init__(self) -> None:
        self.ConfigName = ""
        self.CanonicalMediaName = ""
        self.StyleSheet = ""
        self.PlotType = 0
        self.CenterPlot = False
        self.UseStandardScale = False
        self.StandardScale = 0


class FakePlot:
    def __init__(self) -> None:
        self.calls: list[tuple[str, str]] = []

    def PlotToFile(self, path: str, plotter: str) -> bool:
        self.calls.append((path, plotter))
        Path(path).write_bytes(b"%PDF-1.4 mock")
        return True


class FakeLinetype:
    def __init__(self, name: str) -> None:
        self.Name = name


class FakeLinetypes:
    def __init__(self) -> None:
        self._items: list[FakeLinetype] = [FakeLinetype("Continuous")]
        self.loaded: list[tuple[str, str]] = []

    @property
    def Count(self) -> int:
        return len(self._items)

    def Item(self, idx: int) -> FakeLinetype:
        return self._items[idx]

    def Load(self, name: str, filename: str) -> None:
        self.loaded.append((name, filename))
        self._items.append(FakeLinetype(name))


class FakeDocument:
    def __init__(self, name: str = "Drawing1.dwg", full_name: str = "C:\\dwg\\Drawing1.dwg") -> None:
        self.Name = name
        self.FullName = full_name
        self.Path = "C:\\dwg"
        self.Saved = True
        self.ReadOnly = False
        self.activated = False
        self._counter = 0
        self._handles: dict[str, FakeEntity] = {}
        self.Layers = FakeLayers()
        self.Linetypes = FakeLinetypes()
        self.ActiveLayer = self.Layers.Item("0")
        self.Blocks = FakeBlocks()
        self.ModelSpace = FakeSpace(self)
        self.PaperSpace = FakeSpace(self)
        self.ActiveLayout = FakeLayout()
        self.Plot = FakePlot()
        self.undo_events: list[str] = []
        self.commands: list[str] = []
        self.regens: list[int] = []
        self.closed_args: list[bool] = []
        self.saved_as: list[str] = []

    def Activate(self) -> None:
        self.activated = True

    def _next_handle(self) -> int:
        self._counter += 1
        return self._counter

    def HandleToObject(self, handle: str) -> FakeEntity:
        if handle not in self._handles:
            raise KeyError(handle)
        return self._handles[handle]

    def StartUndoMark(self) -> None:
        self.undo_events.append("start")

    def EndUndoMark(self) -> None:
        self.undo_events.append("end")

    def SendCommand(self, cmd: str) -> None:
        self.commands.append(cmd)

    def Save(self) -> None:
        self.Saved = True

    def SaveAs(self, path: str) -> None:
        self.FullName = path
        self.Name = Path(path).name
        self.saved_as.append(path)

    def Close(self, save: bool = False) -> None:
        self.closed_args.append(save)

    def Regen(self, vp: int) -> None:
        self.regens.append(vp)


class FakeDocuments:
    def __init__(self, app: "FakeApp", docs: list[FakeDocument] | None = None) -> None:
        self._app = app
        self._docs = docs if docs is not None else [FakeDocument()]

    @property
    def Count(self) -> int:
        return len(self._docs)

    def Item(self, idx: int) -> FakeDocument:
        return self._docs[idx]

    def Add(self, template: str | None = None) -> FakeDocument:
        doc = FakeDocument(name=f"Drawing{len(self._docs) + 1}.dwg")
        doc.template = template
        self._docs.append(doc)
        self._app.ActiveDocument = doc
        return doc

    def Open(self, path: str, read_only: bool = False) -> FakeDocument:
        doc = FakeDocument(name=Path(path).name, full_name=path)
        doc.ReadOnly = read_only
        self._docs.append(doc)
        self._app.ActiveDocument = doc
        return doc


class FakeApp:
    def __init__(self, name: str = "AutoCAD", version: str = "25.1", docs: list[FakeDocument] | None = None) -> None:
        self.Name = name
        self.Version = version
        self.Visible = False
        self.Documents = FakeDocuments(self, docs=docs)
        self.ActiveDocument = self.Documents.Item(0) if self.Documents.Count > 0 else None
        self.zoom_calls: list[tuple] = []

    def ZoomExtents(self) -> None:
        self.zoom_calls.append(("extents",))

    def ZoomAll(self) -> None:
        self.zoom_calls.append(("all",))

    def ZoomPrevious(self) -> None:
        self.zoom_calls.append(("previous",))

    def ZoomWindow(self, p1, p2) -> None:
        self.zoom_calls.append(("window", p1, p2))


class FakeCOMClient:
    def __init__(self, active: dict[str, FakeApp] | None = None, launchable: dict[str, FakeApp] | None = None) -> None:
        self.active = active or {}
        self.launchable = launchable or {}
        self.dispatched: list[str] = []

    def GetActiveObject(self, progid: str):
        if progid in self.active:
            return self.active[progid]
        raise FakeComError(-2147221021, f"Not running: {progid}")

    def Dispatch(self, progid: str):
        self.dispatched.append(progid)
        if progid in self.launchable:
            return self.launchable[progid]
        raise FakeComError(-2147221005, f"Not installed: {progid}")


def make_conn() -> CADConnection:
    app = FakeApp()
    return CADConnection(app=app, doc=app.ActiveDocument, progid="AutoCAD.Application")


# ---------------------------------------------------------------------------
# Connection, retry, and undo tests
# ---------------------------------------------------------------------------

class TestCOMCore(unittest.TestCase):
    def test_progid_fallback_to_zwcad(self) -> None:
        zw_app = FakeApp(name="ZWCAD", version="2025")
        client = FakeCOMClient(active={"ZWCAD.Application": zw_app})
        conn = connect_cad(com_client=client)
        self.assertEqual(conn.progid, "ZWCAD.Application")
        self.assertEqual(conn.app_name, "ZWCAD")

    def test_explicit_progid_override(self) -> None:
        acad = FakeApp(name="AutoCAD")
        zw = FakeApp(name="ZWCAD")
        client = FakeCOMClient(active={"AutoCAD.Application": acad, "ZWCAD.Application": zw})
        conn = connect_cad(progid="ZWCAD.Application", com_client=client)
        self.assertEqual(conn.progid, "ZWCAD.Application")

    def test_no_running_cad_without_launch_errors(self) -> None:
        client = FakeCOMClient(active={}, launchable={"AutoCAD.Application": FakeApp()})
        with self.assertRaises(CADConnectionError):
            connect_cad(launch=False, com_client=client)

    def test_launch_dispatches_and_sets_visible(self) -> None:
        app = FakeApp(docs=[])
        client = FakeCOMClient(active={}, launchable={"AutoCAD.Application": app})
        conn = connect_cad(launch=True, com_client=client)
        self.assertEqual(client.dispatched, ["AutoCAD.Application"])
        self.assertTrue(app.Visible)
        self.assertIsNotNone(conn.doc)

    def test_select_named_document(self) -> None:
        d1 = FakeDocument("First.dwg", "C:\\First.dwg")
        d2 = FakeDocument("Second.dwg", "C:\\Second.dwg")
        app = FakeApp(docs=[d1, d2])
        client = FakeCOMClient(active={"AutoCAD.Application": app})
        conn = connect_cad(doc_name="second.dwg", com_client=client)
        self.assertEqual(conn.doc.Name, "Second.dwg")

    def test_select_duplicate_document_name_requires_full_path(self) -> None:
        d1 = FakeDocument("hook.dwg", "D:\\Downloads\\hook.dwg")
        d1.ReadOnly = True
        d2 = FakeDocument("hook.dwg", "C:\\Users\\jie\\Documents\\hook.dwg")
        app = FakeApp(docs=[d1, d2])
        client = FakeCOMClient(active={"AutoCAD.Application": app})
        with self.assertRaises(CADConnectionError) as ctx:
            connect_cad(doc_name="hook.dwg", com_client=client)
        self.assertIn("Multiple open documents match", str(ctx.exception))
        self.assertIn("C:\\Users\\jie\\Documents\\hook.dwg", str(ctx.exception))

        # Full path (even with forward slashes) resolves unambiguously
        conn = connect_cad(doc_name="C:/Users/jie/Documents/hook.dwg", com_client=client)
        self.assertFalse(conn.doc.ReadOnly)
        self.assertEqual(conn.doc.FullName, "C:\\Users\\jie\\Documents\\hook.dwg")

    def test_com_retry_recovers_from_call_rejected(self) -> None:
        attempts = {"count": 0}
        sleeps: list[float] = []

        def flaky():
            attempts["count"] += 1
            if attempts["count"] < 3:
                raise FakeComError(RPC_E_CALL_REJECTED, "busy")
            return "ok"

        res = com_retry(flaky, max_retries=5, base_delay=0.01, sleep_fn=sleeps.append)
        self.assertEqual(res, "ok")
        self.assertEqual(attempts["count"], 3)
        self.assertEqual(len(sleeps), 2)

    def test_undo_group_always_ends_on_exception(self) -> None:
        doc = FakeDocument()
        with self.assertRaises(RuntimeError):
            with undo_group(doc):
                raise RuntimeError("boom")
        self.assertEqual(doc.undo_events, ["start", "end"])


# ---------------------------------------------------------------------------
# Operations tests
# ---------------------------------------------------------------------------

class TestAcadOps(unittest.TestCase):
    def setUp(self) -> None:
        self.conn = make_conn()

    def test_drawing_primitives(self) -> None:
        line = acad_ops.draw_line(self.conn, (0, 0), (100, 0), layer="WALL", color=1)
        self.assertEqual(line["layer"], "WALL")
        self.assertEqual(line["color"], 1)
        self.assertAlmostEqual(line["length"], 100.0)

        poly = acad_ops.draw_polyline(self.conn, [(0, 0), (10, 0), (10, 10)], closed=True, width=2.0)
        self.assertEqual(poly["type"], "AcDbPolyline")

        rect = acad_ops.draw_rect(self.conn, (0, 0), (20, 30), layer="RECT")
        self.assertEqual(rect["layer"], "RECT")

        circ = acad_ops.draw_circle(self.conn, (5, 5), radius=10)
        self.assertAlmostEqual(circ["radius"], 10.0)
        self.assertAlmostEqual(circ["area"], math.pi * 100, places=4)

        arc = acad_ops.draw_arc(self.conn, (0, 0), radius=10, start_angle=0, end_angle=90)
        arc_ent = self.conn.doc.HandleToObject(arc["handle"])
        self.assertAlmostEqual(arc_ent.EndAngle, math.pi / 2, places=6)

        txt = acad_ops.draw_text(self.conn, "HELLO", (0, 0), height=5, rotation=45)
        self.assertEqual(txt["text"], "HELLO")

        mtxt = acad_ops.draw_mtext(self.conn, "MULTI\\PLINE", (0, 0), width=50, height=3)
        self.assertEqual(mtxt["text"], "MULTI\\PLINE")

        hatch = acad_ops.draw_hatch(self.conn, [rect["handle"]], pattern="ANSI31", scale=10, angle=45)
        hatch_ent = self.conn.doc.HandleToObject(hatch["handle"])
        self.assertTrue(hatch_ent.evaluated)
        self.assertEqual(len(hatch_ent.outer_loops), 1)

        for kind in ("aligned", "linear", "radial", "diametric"):
            d = acad_ops.draw_dim(self.conn, kind, (0, 0), (10, 0), text_pos=(5, 5))
            self.assertIn("Dimension", d["type"])

    def test_layer_operations_and_freeze_guard(self) -> None:
        ensured = acad_ops.layer_ensure(self.conn, "A-WALL", color=3, lock=True)
        self.assertTrue(ensured["created"])
        self.assertEqual(ensured["color"], 3)
        self.assertTrue(ensured["lock"])

        acad_ops.layer_set_current(self.conn, "A-WALL")
        with self.assertRaises(CADOperationError):
            acad_ops.layer_update(self.conn, "A-WALL", freeze=True)

        acad_ops.layer_update(self.conn, "A-WALL", on=False)
        listed = acad_ops.layer_list(self.conn)
        self.assertEqual(listed["active"], "A-WALL")
        self.assertEqual(listed["count"], 2)

    def test_query_stats_and_csv_export(self) -> None:
        acad_ops.draw_line(self.conn, (0, 0), (10, 0), layer="L1")
        acad_ops.draw_line(self.conn, (0, 0), (20, 0), layer="L1")
        acad_ops.draw_circle(self.conn, (0, 0), radius=5, layer="L2")
        acad_ops.draw_text(self.conn, "ROOM A", (1, 1), layer="L2")

        with tempfile.TemporaryDirectory() as tmp:
            q_csv = str(Path(tmp) / "query.csv")
            s_csv = str(Path(tmp) / "stats.csv")
            q = acad_ops.query_entities(self.conn, layer="L1", entity_type="line", csv_path=q_csv)
            self.assertEqual(q["total_matched"], 2)
            self.assertTrue(Path(q_csv).exists())
            with Path(q_csv).open(encoding="utf-8-sig") as fh:
                rows = list(csv.DictReader(fh))
                self.assertEqual(len(rows), 2)

            q_txt = acad_ops.query_entities(self.conn, text_contains="room")
            self.assertEqual(q_txt["total_matched"], 1)

            st = acad_ops.entity_stats(self.conn, csv_path=s_csv)
            self.assertEqual(st["total_count"], 4)
            self.assertGreater(st["total_length"], 30.0)
            self.assertGreater(st["total_area"], 70.0)
            self.assertTrue(Path(s_csv).exists())

    def test_modify_operations(self) -> None:
        l1 = acad_ops.draw_line(self.conn, (0, 0), (10, 0), layer="OLD")
        t1 = acad_ops.draw_text(self.conn, "BEFORE", (0, 0), layer="OLD")

        acad_ops.modify_entities(self.conn, "set-layer", handles=[l1["handle"]], new_layer="NEW")
        self.assertEqual(self.conn.doc.HandleToObject(l1["handle"]).Layer, "NEW")

        acad_ops.modify_entities(self.conn, "set-color", handles=[l1["handle"]], color=2)
        self.assertEqual(self.conn.doc.HandleToObject(l1["handle"]).Color, 2)

        acad_ops.modify_entities(self.conn, "move", handles=[l1["handle"]], offset=(5, 5))
        self.assertEqual(len(self.conn.doc.HandleToObject(l1["handle"]).moves), 1)

        copied = acad_ops.modify_entities(self.conn, "copy", handles=[l1["handle"]], offset=(10, 0))
        self.assertEqual(len(copied["created_handles"]), 1)

        acad_ops.modify_entities(self.conn, "scale", handles=[l1["handle"]], factor=2.0)
        acad_ops.modify_entities(self.conn, "rotate", handles=[l1["handle"]], angle=90.0)
        self.assertEqual(len(self.conn.doc.HandleToObject(l1["handle"]).scales), 1)
        self.assertEqual(len(self.conn.doc.HandleToObject(l1["handle"]).rotations), 1)

        acad_ops.modify_entities(self.conn, "set-text", handles=[t1["handle"]], text="AFTER")
        self.assertEqual(self.conn.doc.HandleToObject(t1["handle"]).TextString, "AFTER")

        deleted = acad_ops.modify_entities(self.conn, "delete", handles=[l1["handle"]])
        self.assertEqual(deleted["count"], 1)

    def test_block_operations_and_bom(self) -> None:
        blks = acad_ops.block_list(self.conn)
        names = [b["name"] for b in blks["blocks"]]
        self.assertIn("DOOR", names)
        self.assertNotIn("*Model_Space", names)

        d1 = acad_ops.block_insert(self.conn, "DOOR", (0, 0), layer="ARCH", attrs={"ID": "D1", "WIDTH": "900"})
        acad_ops.block_insert(self.conn, "DOOR", (100, 0), layer="ARCH", attrs={"ID": "D1", "WIDTH": "900"})
        self.assertEqual(d1["attributes"]["WIDTH"], "900")

        acad_ops.block_set_attr(self.conn, d1["handle"], "WIDTH", "1000")
        got = acad_ops.block_attrs(self.conn, d1["handle"])
        self.assertEqual(got["attributes"]["WIDTH"], "1000")

        with tempfile.TemporaryDirectory() as tmp:
            bom_csv = str(Path(tmp) / "bom.csv")
            bom = acad_ops.block_bom(self.conn, csv_path=bom_csv)
            self.assertEqual(bom["total_instances"], 2)
            self.assertEqual(bom["unique_entries"], 2)
            self.assertTrue(Path(bom_csv).exists())

    def test_document_pdf_and_send_command(self) -> None:
        info = acad_ops.doc_info(self.conn)
        self.assertEqual(info["name"], "Drawing1.dwg")

        docs = acad_ops.doc_list(self.conn)
        self.assertEqual(docs["count"], 1)

        acad_ops.doc_zoom(self.conn, mode="extents")
        acad_ops.doc_regen(self.conn, viewport="all")
        self.assertEqual(self.conn.app.zoom_calls[-1], ("extents",))
        self.assertEqual(self.conn.doc.regens[-1], 1)

        cmd_res = acad_ops.send_command(self.conn, "ZOOM E")
        self.assertTrue(cmd_res["sent"].endswith("\n"))
        raw_res = acad_ops.send_command(self.conn, "ESC", raw=True)
        self.assertEqual(raw_res["sent"], "ESC")

        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = str(Path(tmp) / "out.pdf")
            self.conn.doc.vars = {"BACKGROUNDPLOT": 2}
            self.conn.doc.GetVariable = lambda name: self.conn.doc.vars.get(name)
            self.conn.doc.SetVariable = lambda name, val: self.conn.doc.vars.__setitem__(name, val)
            exported = acad_ops.doc_export_pdf(self.conn, pdf_path)
            self.assertTrue(Path(exported["output_path"]).exists())
            self.assertEqual(exported["plotter"], "DWG To PDF.pc3")
            # BACKGROUNDPLOT restored to original value
            self.assertEqual(self.conn.doc.vars["BACKGROUNDPLOT"], 2)

            dwg_path = str(Path(tmp) / "saved.dwg")
            acad_ops.doc_save_as(self.conn, dwg_path)
            acad_ops.doc_save(self.conn)
            acad_ops.doc_close(self.conn, save=True)
            self.assertEqual(self.conn.doc.closed_args, [True])

    def test_batch_with_refs_and_single_undo(self) -> None:
        ops = [
            {"id": "box", "op": "draw.rect", "corner1": [0, 0], "corner2": [100, 50], "layer": "WALL"},
            {"op": "draw.hatch", "boundary_handles": ["$box"], "pattern": "SOLID", "layer": "FILL"},
            {"op": "draw.text", "text": "OK", "position": [20, 20]},
        ]
        res = acad_ops.run_batch(self.conn, ops)
        self.assertEqual(res["total"], 3)
        self.assertEqual(res["succeeded"], 3)
        self.assertEqual(res["failed"], 0)
        self.assertIn("$box", res["refs"])
        self.assertEqual(self.conn.doc.undo_events, ["start", "end"])

    def test_batch_continue_on_error(self) -> None:
        ops = [
            {"op": "unknown.op"},
            {"op": "draw.line", "start": [0, 0], "end": [10, 0]},
        ]
        res = acad_ops.run_batch(self.conn, ops, continue_on_error=True)
        self.assertEqual(res["succeeded"], 1)
        self.assertEqual(res["failed"], 1)

    def test_circle_circumference_fallback(self) -> None:
        circ = self.conn.doc.ModelSpace._register(
            "AcDbCircle", Circumference=314.159265, Area=7853.981634, Radius=50.0
        )
        q = acad_ops.query_entities(self.conn, handles=[circ.Handle])
        self.assertAlmostEqual(q["entities"][0]["length"], 314.159265, places=5)

    def test_linetype_autoload_on_layer_ensure(self) -> None:
        lyr = acad_ops.layer_ensure(self.conn, "CENTERLINE", linetype="CENTER", color=7)
        self.assertEqual(lyr["linetype"], "CENTER")
        self.assertEqual(self.conn.doc.Linetypes.loaded, [("CENTER", "acadiso.lin")])

    def test_text_align_and_dim_styling(self) -> None:
        t = acad_ops.draw_text(
            self.conn, "TITLE", (100, 30), height=5.0, align="middle-center", style="GB_TXT"
        )
        t_ent = self.conn.doc.HandleToObject(t["handle"])
        self.assertEqual(t_ent.Alignment, 10)
        self.assertEqual(t_ent.StyleName, "GB_TXT")
        self.assertIsNotNone(t_ent.TextAlignmentPoint)

        d = acad_ops.draw_dim(
            self.conn,
            "linear",
            (0, 0),
            (22, 0),
            text_pos=(11, 8),
            text_override="%%C22",
            text_height=3.5,
            arrow_size=2.8,
            precision=0,
        )
        d_ent = self.conn.doc.HandleToObject(d["handle"])
        self.assertEqual(d_ent.TextOverride, "%%C22")
        self.assertEqual(d_ent.TextHeight, 3.5)
        self.assertEqual(d_ent.ArrowheadSize, 2.8)
        self.assertEqual(d_ent.PrimaryUnitsPrecision, 0)

        r = acad_ops.draw_dim(self.conn, "radial", (0, 0), (10, 0), text_pos=(15, 5))
        r_ent = self.conn.doc.HandleToObject(r["handle"])
        self.assertIsNotNone(r_ent.TextPosition)

    def test_doc_save_guards_and_activate(self) -> None:
        # Read-only guard
        self.conn.doc.ReadOnly = True
        with self.assertRaises(CADOperationError) as ro_ctx:
            acad_ops.doc_save(self.conn)
        self.assertIn("read-only", str(ro_ctx.exception).lower())

        # Unsaved (empty FullName) guard
        self.conn.doc.ReadOnly = False
        self.conn.doc.FullName = ""
        with self.assertRaises(CADOperationError) as unsaved_ctx:
            acad_ops.doc_save(self.conn)
        self.assertIn("save-as", str(unsaved_ctx.exception).lower())

        # doc_activate & doc_list read_only reporting
        self.conn.doc.FullName = "C:\\dwg\\Drawing1.dwg"
        self.conn.doc.ReadOnly = True
        listed = acad_ops.doc_list(self.conn)
        self.assertTrue(listed["documents"][0]["read_only"])
        activated = acad_ops.doc_activate(self.conn)
        self.assertTrue(self.conn.doc.activated)
        self.assertEqual(activated["name"], "Drawing1.dwg")

    def test_batch_cli_aliases_and_hyphen_keys(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            q_csv = str(Path(tmp) / "alias_q.csv")
            pdf_out = str(Path(tmp) / "alias_out.pdf")
            ops = [
                {"id": "r1", "op": "draw.rect", "c1": [0, 0], "c2": [100, 50], "layer": "W"},
                {"op": "draw.hatch", "handles": ["$r1"], "pattern": "SOLID"},
                {"op": "draw.text", "text": "ROOM", "pos": [10, 10], "height": 5},
                {
                    "op": "draw.dim",
                    "type": "linear",
                    "p1": [0, 0],
                    "p2": [100, 0],
                    "text-pos": [50, -10],
                    "text-override": "%%C100",
                    "text-height": 3.5,
                },
                {"op": "query", "type": "polyline", "csv": q_csv},
                {"op": "doc.export_pdf", "output": pdf_out},
            ]
            res = acad_ops.run_batch(self.conn, ops)
            self.assertEqual(res["failed"], 0)
            self.assertEqual(res["succeeded"], 6)
            self.assertTrue(Path(q_csv).exists())
            self.assertTrue(Path(pdf_out).exists())

        with self.assertRaises(CADOperationError):
            acad_ops.run_batch(
                self.conn,
                [{"op": "draw.rect", "c1": [0, 0], "corner1": [1, 1], "c2": [10, 10]}],
            )


# ---------------------------------------------------------------------------
# CLI tests
# ---------------------------------------------------------------------------

class TestCLI(unittest.TestCase):
    def _run_cli(self, argv: list[str], conn: CADConnection | None = None, connector=None):
        buf = io.StringIO()
        with patch("sys.stdout", buf):
            code = acad_cli.main(argv, conn=conn, connector=connector or (lambda **_: make_conn()))
        payload = json.loads(buf.getvalue())
        return code, payload

    def test_cli_doc_info_and_draw_line(self) -> None:
        conn = make_conn()
        code, data = self._run_cli(["doc", "info", "--pretty"], conn=conn)
        self.assertEqual(code, 0)
        self.assertTrue(data["ok"])
        self.assertEqual(data["data"]["name"], "Drawing1.dwg")

        code, draw = self._run_cli(
            ["draw", "line", "--start", "0,0", "--end", "50,0", "--layer", "CLI", "--no-undo"],
            conn=conn,
        )
        self.assertEqual(code, 0)
        self.assertTrue(draw["ok"])
        self.assertEqual(draw["data"]["layer"], "CLI")

    def test_cli_error_envelope(self) -> None:
        def failing_connector(**_):
            raise CADConnectionError("No CAD running")

        code, data = self._run_cli(["doc", "info"], connector=failing_connector)
        self.assertEqual(code, 1)
        self.assertFalse(data["ok"])
        self.assertEqual(data["error"]["type"], "CADConnectionError")

    def test_cli_batch_file(self) -> None:
        conn = make_conn()
        sample = REPO_ROOT / "skills" / "autocad" / "examples" / "floor_plan_batch.json"
        code, data = self._run_cli(["batch", "--file", str(sample)], conn=conn)
        self.assertEqual(code, 0)
        self.assertTrue(data["ok"])
        self.assertEqual(data["data"]["failed"], 0)

    def test_cli_leading_dash_values_and_text_not_hoisted(self) -> None:
        conn = make_conn()
        code, res = self._run_cli(["cmd", "--command", "-PURGE A * N"], conn=conn)
        self.assertEqual(code, 0)
        self.assertTrue(res["ok"])
        self.assertEqual(res["data"]["sent"], "-PURGE A * N\n")

        code, txt = self._run_cli(
            ["draw", "text", "--text", "--pretty", "--pos", "-10,-20"],
            conn=conn,
        )
        self.assertEqual(code, 0)
        self.assertTrue(txt["ok"])
        self.assertEqual(txt["data"]["text"], "--pretty")

        code, line = self._run_cli(
            ["draw", "line", "--start", "-10,20", "--end", "-30,-40"],
            conn=conn,
        )
        self.assertEqual(code, 0)
        self.assertTrue(line["ok"])

    def test_cli_argument_errors_return_json(self) -> None:
        conn = make_conn()
        code, missing = self._run_cli(["draw", "line", "--start", "0,0"], conn=conn)
        self.assertEqual(code, 1)
        self.assertFalse(missing["ok"])
        self.assertEqual(missing["error"]["type"], "CADArgumentError")
        self.assertIn("--end", missing["error"]["message"])

        code, unknown = self._run_cli(["doc", "info", "--bogus-flag"], conn=conn)
        self.assertEqual(code, 1)
        self.assertFalse(unknown["ok"])
        self.assertEqual(unknown["error"]["type"], "CADArgumentError")


# ---------------------------------------------------------------------------
# Repository metadata & skill integrity tests
# ---------------------------------------------------------------------------

class TestSkillIntegrity(unittest.TestCase):
    def test_plugin_json_valid(self) -> None:
        plugin = json.loads((REPO_ROOT / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual(plugin["name"], "autocad-skill")
        self.assertIn("description", plugin)

    def test_skill_frontmatter_and_links(self) -> None:
        skill_path = REPO_ROOT / "skills" / "autocad" / "SKILL.md"
        text = skill_path.read_text(encoding="utf-8")
        self.assertTrue(text.startswith("---\n"))
        end_idx = text.find("\n---", 4)
        self.assertGreater(end_idx, 0)
        fm = text[4:end_idx]
        self.assertIn("name: autocad", fm)
        self.assertIn("description:", fm)

        for match in re.finditer(r"\]\((\./[^)]+)\)", text):
            target = (skill_path.parent / match.group(1)).resolve()
            self.assertTrue(target.exists(), f"Broken relative link in SKILL.md: {match.group(1)}")

        # Skill docs must not hardcode repo-root paths that break when installed externally
        self.assertNotIn("skills/autocad/scripts/acad_cli.py", text)
        cmds_text = (REPO_ROOT / "skills" / "autocad" / "references" / "commands.md").read_text(encoding="utf-8")
        self.assertNotIn("skills/autocad/scripts/acad_cli.py", cmds_text)

    def test_sample_batch_json_valid(self) -> None:
        sample = REPO_ROOT / "skills" / "autocad" / "examples" / "floor_plan_batch.json"
        data = json.loads(sample.read_text(encoding="utf-8"))
        self.assertIn("operations", data)
        self.assertIsInstance(data["operations"], list)
        self.assertGreater(len(data["operations"]), 0)


if __name__ == "__main__":
    unittest.main()
