"""Coherent catalog startup for Streamlit's long-lived worker process.

A running worker can still hold modules from the last GitHub release.
Refresh that module and its dependent catalog modules once, before the
app imports their names. A genuinely incomplete deploy fails closed.
"""
from __future__ import annotations
import importlib
import sys
from pathlib import Path

RELEASE = "0.13.1"
_REQUIRED = ("Entry", "collect", "from_zip", "from_manifest", "verify_manifest_upload",
             "search", "content_text", "auto_choice", "route_query", "Hit",
             "SearchIndex", "interpret", "is_simulated_workbook")
_DEPENDENTS = ("demo_catalog", "large_catalog", "search_benchmark",
               "scale_benchmark", "stress_benchmark")


def ensure_catalog_current() -> bool:
    expected = Path(__file__).resolve().with_name("catalog.py")
    module = importlib.import_module("catalog")
    origin = getattr(module, "__file__", None)
    if not origin or Path(origin).resolve() != expected:
        raise ImportError("The catalog module did not resolve to the application's catalog.py")

    def ready():
        return (getattr(module, "CATALOG_API_VERSION", None) == RELEASE
                and all(hasattr(module, name) for name in _REQUIRED))

    # Also detect stale dependent modules even if Streamlit has already
    # refreshed catalog.py in isolation before executing the entrypoint.
    stale_deps = []
    for name in _DEPENDENTS:
        dep = sys.modules.get(name)
        if dep is None:
            continue
        if name in ("demo_catalog", "large_catalog"):
            stale = getattr(dep, "Entry", None) is not getattr(module, "Entry", None)
        else:
            stale = (getattr(dep, "SearchIndex", None) is not getattr(module, "SearchIndex", None)
                     or getattr(dep, "search", None) is not getattr(module, "search", None)
                     or getattr(dep, "auto_choice", None) is not getattr(module, "auto_choice", None))
        if stale:
            stale_deps.append(name)
    if ready() and not stale_deps:
        return False

    importlib.invalidate_caches()
    if not ready():
        module = importlib.reload(module)
        if not ready():
            raise ImportError("Catalog release is incomplete; restart the Streamlit worker after deployment")
    # Refresh the whole small graph in dependency order; this also clears
    # the lru_cache of entries created using the previous dataclass.
    for name in _DEPENDENTS:
        if name in sys.modules:
            importlib.reload(sys.modules[name])
    return True
