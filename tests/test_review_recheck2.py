"""全面复验（Recheck 42e13b0）延伸 21 项语义检查的常驻回归入口。"""
from __future__ import annotations
try:
    from .verify_semantics import Core, Window
except ImportError:  # unittest discover -s tests
    from verify_semantics import Core, Window
