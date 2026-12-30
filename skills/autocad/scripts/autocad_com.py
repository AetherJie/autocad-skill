"""Windows COM connection, retry, VARIANT, and undo helpers for CAD apps.

Supports Autodesk AutoCAD, ZWCAD, and GstarCAD via late-bound Windows COM
(``pywin32``). Imports ``win32com`` and ``pythoncom`` lazily so the module
remains importable and unit-testable on non-Windows hosts without ``pywin32``.
"""

from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
import time
from typing import Any, Callable, Iterator, Sequence, Tuple, TypeVar

T = TypeVar("T")

DEFAULT_PROGIDS: Tuple[str, ...] = (
    "AutoCAD.Application",
    "ZWCAD.Application",
    "GCAD.Application",
    "GstarCAD.Application",
)

# COM busy HRESULTs returned when AutoCAD is mid-command or showing a dialog
RPC_E_CALL_REJECTED = -2147418111  # 0x80010001
RPC_E_SERVERCALL_RETRYLATER = -2147417846  # 0x8001010A
RETRYABLE_HRESULTS = frozenset({RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER})


class AutoCADError(RuntimeError):
    """Base exception for AutoCAD skill errors."""


class CADConnectionError(AutoCADError):
    """Raised when attaching to or launching a CAD application fails."""


class CADOperationError(AutoCADError):
    """Raised when a CAD automation operation fails or receives invalid input."""


def _load_com() -> Tuple[Any, Any]:
    """Lazily import ``win32com.client`` and ``pythoncom``."""
    try:
        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        req_path = Path(__file__).resolve().with_name("requirements.txt")
        raise CADConnectionError(
            "pywin32 is required on Windows to control AutoCAD via COM. "
            f'Install it with: pip install "pywin32>=306" (or: pip install -r "{req_path}")'
        ) from exc
    return win32com.client, pythoncom


def _try_load_com() -> Tuple[Any, Any]:
    """Return ``(win32com.client, pythoncom)`` or ``(None, None)`` if absent."""
    try:
        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]
    except ImportError:
        return None, None
    return win32com.client, pythoncom


def _extract_hresult(exc: BaseException) -> int | None:
    """Best-effort extraction of COM HRESULT from a ``com_error``-like exception."""
    hr = getattr(exc, "hresult", None)
    if isinstance(hr, int):
        return hr
    if exc.args and isinstance(exc.args[0], int):
        return exc.args[0]
    return None


def is_retryable_com_error(exc: BaseException) -> bool:
    """Return True if *exc* represents a transient COM busy rejection."""
    hr = _extract_hresult(exc)
    return hr in RETRYABLE_HRESULTS


def com_retry(
    func: Callable[[], T],
    max_retries: int = 8,
    base_delay: float = 0.15,
    sleep_fn: Callable[[float], None] = time.sleep,
) -> T:
    """Execute *func*, retrying with exponential backoff on COM busy errors."""
    attempt = 0
    while True:
        try:
            return func()
        except Exception as exc:
            if not is_retryable_com_error(exc) or attempt >= max_retries:
                raise
            delay = base_delay * (2**attempt)
            sleep_fn(min(delay, 2.0))
            attempt += 1


def _make_variant(type_code_name: str, data: Tuple[Any, ...]) -> Any:
    """Wrap *data* in a ``win32com.client.VARIANT`` when ``pywin32`` is available."""
    win32_client, pythoncom = _try_load_com()
    if win32_client is None or pythoncom is None:
        return data
    vt = pythoncom.VT_ARRAY | getattr(pythoncom, type_code_name)
    return win32_client.VARIANT(vt, data)


def pt3d(x: float, y: float, z: float = 0.0) -> Any:
    """Build a 3D double SAFEARRAY VARIANT for COM coordinate arguments."""
    return _make_variant("VT_R8", (float(x), float(y), float(z)))


def pts2d(points: Sequence[Sequence[float]]) -> Any:
    """Build a flattened 2D double SAFEARRAY VARIANT for ``AddLightWeightPolyline``."""
    if len(points) < 2:
        raise CADOperationError("Polyline requires at least 2 points.")
    flat: list[float] = []
    for pt in points:
        if len(pt) < 2:
            raise CADOperationError(f"Point must contain at least (x, y): {pt!r}")
        flat.append(float(pt[0]))
        flat.append(float(pt[1]))
    return _make_variant("VT_R8", tuple(flat))


def obj_array(entities: Sequence[Any]) -> Any:
    """Build a VT_DISPATCH SAFEARRAY VARIANT (e.g., for ``Hatch.AppendOuterLoop``)."""
    if not entities:
        raise CADOperationError("At least one entity is required.")
    return _make_variant("VT_DISPATCH", tuple(entities))


def normalize_point3d(pt: Sequence[float]) -> Tuple[float, float, float]:
    """Normalize a 2D or 3D numeric sequence to ``(x, y, z)`` floats."""
    if len(pt) == 2:
        return (float(pt[0]), float(pt[1]), 0.0)
    if len(pt) >= 3:
        return (float(pt[0]), float(pt[1]), float(pt[2]))
    raise CADOperationError(f"Point must have 2 or 3 coordinates, got: {pt!r}")


@dataclass
class CADConnection:
    """Active handle to a CAD COM Application and Document."""

    app: Any
    doc: Any
    progid: str
    _use_com_retry: bool = True

    @property
    def version(self) -> str:
        try:
            return str(com_retry(lambda: self.app.Version))
        except Exception:
            return "unknown"

    @property
    def app_name(self) -> str:
        try:
            return str(com_retry(lambda: self.app.Name))
        except Exception:
            return self.progid

    @property
    def model_space(self) -> Any:
        return com_retry(lambda: self.doc.ModelSpace)

    @property
    def paper_space(self) -> Any:
        return com_retry(lambda: self.doc.PaperSpace)

    def get_space(self, space: str = "model") -> Any:
        key = (space or "model").strip().lower()
        if key in ("model", "modelspace", "ms"):
            return self.model_space
        if key in ("paper", "paperspace", "ps"):
            return self.paper_space
        raise CADOperationError(
            f"Unsupported space '{space}'. Expected 'model' or 'paper'."
        )


def _select_document(app: Any, doc_name: str | None, launch: bool) -> Any:
    """Resolve the target Document from *app*.

    Matches full paths first (case-insensitive). When matching by basename
    ``Name`` and multiple open drawings share the same name (for example, a
    read-only copy alongside a writable drawing), raises
    :class:`CADConnectionError` listing each full path so the caller can
    disambiguate with ``--doc <full_path>``.
    """
    docs = com_retry(lambda: app.Documents)
    count = com_retry(lambda: docs.Count)

    if doc_name:
        target = doc_name.strip().lower()
        target_norm = target.replace("/", "\\")
        name_matches: list[tuple[Any, str]] = []
        for idx in range(count):
            candidate = com_retry(lambda i=idx: docs.Item(i))
            name = str(com_retry(lambda c=candidate: c.Name))
            full_name = ""
            try:
                full_name = str(com_retry(lambda c=candidate: c.FullName))
            except Exception:
                pass
            if full_name and full_name.lower().replace("/", "\\") == target_norm:
                return candidate
            if name.lower() == target:
                name_matches.append((candidate, full_name or name))

        if len(name_matches) == 1:
            return name_matches[0][0]
        if len(name_matches) > 1:
            paths = ", ".join(p for _, p in name_matches)
            raise CADConnectionError(
                f"Multiple open documents match '{doc_name}': {paths}. "
                "Specify the full path with --doc to avoid editing the wrong drawing."
            )
        raise CADConnectionError(f"Open document not found: {doc_name}")

    if count == 0:
        if not launch:
            raise CADConnectionError(
                "CAD application is running, but no drawing is open. "
                "Open a drawing or pass --launch to create one."
            )
        return com_retry(lambda: docs.Add())

    return com_retry(lambda: app.ActiveDocument)


def connect_cad(
    progid: str | None = None,
    launch: bool = False,
    doc_name: str | None = None,
    com_client: Any = None,
    progids: Sequence[str] | None = None,
) -> CADConnection:
    """Attach to a running CAD COM server (or launch one if *launch* is True).

    Parameters
    ----------
    progid:
        Explicit COM ProgID (e.g., ``"AutoCAD.Application"`` or
        ``"ZWCAD.Application"``). When omitted, probes ``DEFAULT_PROGIDS``.
    launch:
        When True and no running instance is found, invokes ``Dispatch`` to
        start the CAD application and make it visible.
    doc_name:
        Optional open document name or full path to target instead of
        ``ActiveDocument``.
    com_client:
        Optional injected COM client exposing ``GetActiveObject`` and
        ``Dispatch`` (used by unit tests).
    progids:
        Optional override list of ProgIDs to probe when *progid* is None.
    """
    client = com_client
    if client is None:
        client, _ = _load_com()

    candidates: Tuple[str, ...]
    if progid:
        candidates = (progid,)
    elif progids:
        candidates = tuple(progids)
    else:
        candidates = DEFAULT_PROGIDS

    errors: list[str] = []

    # First pass: try attaching to an already-running instance.
    for candidate in candidates:
        try:
            app = client.GetActiveObject(candidate)
            doc = _select_document(app, doc_name=doc_name, launch=launch)
            return CADConnection(app=app, doc=doc, progid=candidate)
        except CADConnectionError:
            raise
        except Exception as exc:
            errors.append(f"{candidate}: {exc}")

    # Second pass: optionally launch the first matching ProgID.
    if launch:
        for candidate in candidates:
            try:
                app = client.Dispatch(candidate)
                try:
                    app.Visible = True
                except Exception:
                    pass
                doc = _select_document(app, doc_name=doc_name, launch=True)
                return CADConnection(app=app, doc=doc, progid=candidate)
            except Exception as exc:
                errors.append(f"launch {candidate}: {exc}")

    tried = ", ".join(candidates)
    detail = "; ".join(errors[-3:]) if errors else "no matching COM server found"
    hint = "" if launch else " Start AutoCAD/ZWCAD/GstarCAD first, or pass --launch."
    raise CADConnectionError(
        f"Could not connect to a CAD application (tried: {tried}). {detail}.{hint}"
    )


@contextmanager
def undo_group(doc: Any, enabled: bool = True) -> Iterator[None]:
    """Wrap CAD mutations inside a single ``StartUndoMark`` / ``EndUndoMark`` group."""
    if not enabled or doc is None:
        yield
        return

    started = False
    try:
        com_retry(lambda: doc.StartUndoMark())
        started = True
    except Exception:
        started = False

    try:
        yield
    finally:
        if started:
            try:
                com_retry(lambda: doc.EndUndoMark())
            except Exception:
                pass
