"""测试文件并发锁与 _locked_write 装饰器。"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from timeverse_office_doc_mcp.common.error_handler import ToolError
from timeverse_office_doc_mcp.common.file_lock import _locked_write, file_lock_mgr
from timeverse_office_doc_mcp.common.path_guard import path_guard


@pytest.fixture(autouse=True)
def allow_tmp(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """将 tmp_path 加入 PathGuard 白名单。"""
    monkeypatch.setattr(path_guard, "allowed_dirs", [tmp_path.resolve()])


class TestLockedWrite:
    """测试 _locked_write 的 filename 提取与加锁行为。"""

    def test_kwarg_filename_locks_during_call(self, tmp_path: Path) -> None:
        """按关键字传 filename 时应在调用期间持锁，结束后释放。"""
        f = tmp_path / "a.docx"
        f.write_text("x")
        held: list[bool] = []

        @_locked_write
        def handler(name: str, filename: str | None = None) -> str:
            held.append(file_lock_mgr.is_held(str(f.resolve())))
            return "ok"

        assert handler("x", filename=str(f)) == "ok"
        assert held == [True]
        assert not file_lock_mgr.is_held(str(f.resolve()))

    def test_positional_filename_locks(self, tmp_path: Path) -> None:
        """filename 为首个位置参数时也应正常持锁。"""
        f = tmp_path / "b.docx"
        f.write_text("x")
        held: list[bool] = []

        @_locked_write
        def handler(filename: str) -> str:
            held.append(file_lock_mgr.is_held(str(f.resolve())))
            return "ok"

        assert handler(str(f)) == "ok"
        assert held == [True]

    def test_missing_filename_raises_tool_error(self) -> None:
        """无法提取 filename 时应明确报错，而非静默跳过加锁。"""

        @_locked_write
        def handler(name: str) -> str:
            return "should-not-reach"

        with pytest.raises(ToolError, match="无法提取 filename"):
            handler(name="x")

    def test_session_mode_skips_lock(self, tmp_path: Path) -> None:
        """session 模式不落盘，应跳过加锁。"""
        f = tmp_path / "c.docx"
        f.write_text("x")
        called: list[str] = []

        @_locked_write
        def handler(filename: str, session_id: str | None = None) -> str:
            called.append(filename)
            return "ok"

        assert handler(str(f), session_id="sess-1") == "ok"
        assert called == [str(f)]

    def test_ppt_write_locks_once_without_double_lock(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """PPT 写操作应整体持锁，且保存阶段不重复加锁。"""
        from timeverse_office_doc_mcp.handlers import ppt_handler

        pptx = tmp_path / "t.pptx"
        ppt_handler.ppt_create_presentation(str(pptx))

        acquired: list[str] = []
        released: list[str] = []
        orig_acquire = file_lock_mgr.acquire
        orig_release = file_lock_mgr.release

        def spy_acquire(file_path: str, *args: Any, **kwargs: Any) -> Any:
            acquired.append(file_path)
            return orig_acquire(file_path, *args, **kwargs)

        def spy_release(file_path: str) -> None:
            released.append(file_path)
            orig_release(file_path)

        monkeypatch.setattr(file_lock_mgr, "acquire", spy_acquire)
        monkeypatch.setattr(file_lock_mgr, "release", spy_release)

        ppt_handler.ppt_add_slide(str(pptx), layout=6, title="测试")

        resolved = str(pptx.resolve())
        assert acquired == [resolved]
        assert released == [resolved]
        assert not file_lock_mgr.is_held(resolved)
