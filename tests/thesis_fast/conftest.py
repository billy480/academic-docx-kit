"""Path bootstrap for self-contained ported thesis_fast tests (no external fixture paths)."""
from __future__ import annotations

import sys
from pathlib import Path

TESTS_DIR = Path(__file__).resolve().parent
SRC_TF = (TESTS_DIR.parents[1] / "src" / "thesis_fast").resolve()
_FLAT_MODULES = ("cli", "common", "raster", "docx_batch", "media_index", "pipeline", "ppt_render")


def _bootstrap():
    for name in _FLAT_MODULES:
        mod = sys.modules.get(name)
        if mod is None:
            continue
        f = getattr(mod, "__file__", None) or ""
        if str(SRC_TF) not in str(Path(f).resolve().parents) if f else False:
            sys.modules.pop(name, None)
    while str(SRC_TF) in sys.path:
        sys.path.remove(str(SRC_TF))
    sys.path.insert(0, str(SRC_TF))


_bootstrap()


def pytest_collection_modifyitems(session, config, items):
    for item in items:
        mod = getattr(item, "module", None)
        if mod is not None and hasattr(mod, "TOOL"):
            mod.TOOL = SRC_TF
