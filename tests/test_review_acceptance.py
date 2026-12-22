"""91b1cc3 验收边界成对检查（7 项）的常驻回归入口。"""
from __future__ import annotations
try:
    from .acceptance_pairs import Core, Gui
except ImportError:  # unittest discover -s tests
    from acceptance_pairs import Core, Gui
