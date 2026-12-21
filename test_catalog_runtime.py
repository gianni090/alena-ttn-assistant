"""Simulate a long-lived worker with imports from the previous release."""
import subprocess
import sys
import unittest

class CatalogRuntimeTests(unittest.TestCase):
    def test_hot_reload_restores_api_and_dependencies(self):
        code = """
import catalog, demo_catalog, large_catalog, search_benchmark, scale_benchmark, stress_benchmark
from catalog_runtime import ensure_catalog_current, RELEASE
assert not ensure_catalog_current()
old=large_catalog.large_entries()[0].__class__
del catalog.from_manifest
del catalog.CATALOG_API_VERSION
assert ensure_catalog_current()
assert catalog.CATALOG_API_VERSION==RELEASE
assert callable(catalog.from_manifest)
assert large_catalog.large_entries()[0].__class__ is catalog.Entry
assert catalog.Entry is not old
assert demo_catalog.Entry is catalog.Entry
assert stress_benchmark.SearchIndex is catalog.SearchIndex
assert not ensure_catalog_current()
"""
        subprocess.run([sys.executable, "-c", code], check=True)

    def test_independently_reloaded_catalog_refreshes_dependencies(self):
        code = """
import importlib, catalog, demo_catalog, large_catalog, search_benchmark, scale_benchmark, stress_benchmark
from catalog_runtime import ensure_catalog_current
old=large_catalog.large_entries()[0].__class__
importlib.reload(catalog)
assert catalog.Entry is not old
assert ensure_catalog_current()
assert large_catalog.large_entries()[0].__class__ is catalog.Entry
assert not ensure_catalog_current()
"""
        subprocess.run([sys.executable, "-c", code], check=True)

if __name__=="__main__":
    unittest.main()
