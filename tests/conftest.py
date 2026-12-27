"""pytest 全局配置。"""

from __future__ import annotations

import pytest

from timeverse_office_doc_mcp.common.path_guard import path_guard


@pytest.fixture(autouse=True)
def _test_safe_blocked_patterns(monkeypatch: pytest.MonkeyPatch) -> None:
    """测试统一使用与平台无关的黑名单。

    Windows 上 pytest 的 tmp_path 位于 AppData\\Local\\Temp 下，
    会命中默认黑名单里的 AppData；测试只保留平台无关的敏感模式。
    """
    monkeypatch.setattr(path_guard, "blocked_patterns", [".ssh", ".env"])
