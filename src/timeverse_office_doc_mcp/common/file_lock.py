"""文件级并发锁管理器。

对应方案 7.6 文件并发锁。
"""

from __future__ import annotations

import functools
import logging
from collections.abc import Callable
from pathlib import Path
from typing import ParamSpec, TypeVar

import filelock

from .error_handler import ToolError

_P = ParamSpec("_P")
_R = TypeVar("_R")

logger = logging.getLogger("timeverse_office_doc_mcp.filelock")


class FileLockManager:
    """文件级并发锁管理器 - 防止多客户端同时写同一文件。"""

    def __init__(self, lock_dir: str | None = None) -> None:
        self.lock_dir = lock_dir or str(
            Path(__file__).resolve().parent.parent.parent.parent / ".locks"
        )
        self._locks: dict[str, filelock.FileLock] = {}

    def acquire(self, file_path: str, timeout: int = 30) -> filelock.FileLock:
        """获取文件锁。"""
        Path(self.lock_dir).mkdir(parents=True, exist_ok=True)
        lock_path = str(Path(self.lock_dir) / (Path(file_path).name + ".lock"))
        lock = filelock.FileLock(lock_path, timeout=timeout)
        lock.acquire()
        self._locks[file_path] = lock
        return lock

    def release(self, file_path: str) -> None:
        """释放文件锁。"""
        lock = self._locks.pop(file_path, None)
        if lock is not None:
            lock.release()

    def is_held(self, file_path: str) -> bool:
        """当前线程/进程是否已持有该文件的锁。"""
        return file_path in self._locks


# 全局单例
file_lock_mgr = FileLockManager()


def _locked_write(func: Callable[_P, _R]) -> Callable[_P, _R]:
    """装饰器：将 handler 调用整体包进文件锁。

    保证「读-改-写」周期（load -> modify -> save）在锁内完成，
    避免多个并发请求读取到同一版本后相互覆盖（丢失更新）。
    session 模式（内存文档）天然互斥，不加锁。

    filename 提取策略（消除"约定脆弱"问题）：
    1. 优先从 kwargs["filename"] 取（MCP 客户端通常按关键字传参）
    2. 退而从 args[0] 取，但要求其类型为 str（防止误取非路径参数）
    3. 两者都取不到时抛 ToolError，而非静默跳过（避免"看似加锁实则没锁"）
    """

    @functools.wraps(func)
    def wrapper(*args: _P.args, **kwargs: _P.kwargs) -> _R:
        session_id: str | None = kwargs.get("session_id")  # type: ignore[assignment]

        # Session 模式跳过加锁（内存文档天然互斥）
        if session_id:
            return func(*args, **kwargs)

        # 提取 filename：优先 kwargs，其次 args[0]（要求 str 类型）
        filename: str | None = kwargs.get("filename")  # type: ignore[assignment]
        if filename is None and args and isinstance(args[0], str):
            filename = args[0]

        # 找不到 filename 时明确报错，而非静默跳过
        if not filename:
            raise ToolError(
                f"@_locked_write 装饰的函数 {func.__name__} 无法提取 filename 参数："
                f"请检查签名是否以 filename 为首个位置参数，或调用时是否按关键字传参"
            )

        from .path_guard import path_guard

        validated = path_guard.validate_path(filename, "write")
        file_lock_mgr.acquire(validated)
        try:
            return func(*args, **kwargs)
        finally:
            file_lock_mgr.release(validated)

    return wrapper
