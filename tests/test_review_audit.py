"""全面审查报告（Audit cce7347）68 项验收的常驻回归入口。"""
from __future__ import annotations

try:
    from .audit_core import Audit
    from .audit_gui import Window
    from .audit_book import Book
    from .audit_io import IO
    from . import audit_grid, audit_paths
except ImportError:  # unittest discover -s tests
    from audit_core import Audit
    from audit_gui import Window
    from audit_book import Book
    from audit_io import IO
    import audit_grid
    import audit_paths

import unittest


class AuditPaths(unittest.TestCase):
    def test_manual_operations(self):
        results = {name: audit_paths.check(name) for name in audit_paths.cases()}
        self.assertTrue(all(results.values()), results)


class AuditGrid(unittest.TestCase):
    def test_formula_arities(self):
        self.assertFalse(audit_grid.run())
