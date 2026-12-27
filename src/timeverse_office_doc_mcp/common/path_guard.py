"""路径安全守卫 - 防止路径遍历和越权访问。

对应方案 7.1 路径沙箱（PathGuard）。
"""

from __future__ import annotations

from pathlib import Path

from ..config import SecurityConfig, ServerConfig
from .error_handler import ToolError


class PathGuard:
    """路径安全守卫 - 可选白名单 + 黑名单保护。

    默认不配置白名单（黑名单模式）：不限制可访问目录，仅拦截黑名单敏感路径；
    配置白名单后启用严格模式：仅允许白名单目录及其子目录。

    相对路径统一锚定到 ServerConfig.BASE_DIR 解析，
    保证 MCP 客户端传入相对路径时结果可预测（不依赖进程 cwd）。
    """

    def __init__(
        self,
        allowed_dirs: list[str] | None = None,
        blocked_patterns: list[str] | None = None,
        max_file_size: int | None = None,
        base_dir: str | None = None,
    ) -> None:
        dirs = allowed_dirs if allowed_dirs is not None else SecurityConfig.ALLOWED_DIRS
        self.allowed_dirs = [Path(d).resolve() for d in dirs]
        self.blocked_patterns = blocked_patterns or SecurityConfig.BLOCKED_PATTERNS
        self.max_file_size = max_file_size or SecurityConfig.MAX_FILE_SIZE
        self.base_dir = Path(base_dir or ServerConfig.BASE_DIR).resolve()

    def _resolve(self, file_path: str) -> Path:
        """解析路径：相对路径锚定到 base_dir，绝对路径直接 resolve。"""
        p = Path(file_path)
        if p.is_absolute():
            return p.resolve()
        return (self.base_dir / p).resolve()

    def validate_path(self, file_path: str, operation: str = "read") -> str:
        """校验文件路径是否安全。

        检查项：
        1. 路径规范化（resolve .. 和符号链接；相对路径锚定到 BASE_DIR）
        2. 是否在允许目录内（未配置白名单时跳过；配置后前缀匹配，覆盖动态子目录）
        3. 是否匹配黑名单模式
        4. 写操作时检查文件扩展名白名单
        5. 文件大小是否超过限制
        """
        resolved = self._resolve(file_path)

        # 检查是否在允许目录内（前缀匹配）
        if not self._is_allowed(resolved):
            raise ToolError(f"路径 '{file_path}'（解析为 '{resolved}'）不在允许的目录范围内")

        # 检查黑名单
        if self._is_blocked(resolved):
            raise ToolError(f"路径 '{file_path}' 被安全策略阻止")

        # 写操作检查扩展名
        if operation == "write":
            allowed_exts = SecurityConfig.ALLOWED_EXTENSIONS
            if resolved.suffix.lower() not in allowed_exts:
                raise ToolError(
                    f"不支持的文件格式: {resolved.suffix}，允许: {', '.join(sorted(allowed_exts))}"
                )

        # 文件大小检查（仅对已存在的文件）
        if (
            resolved.exists()
            and resolved.is_file()
            and resolved.stat().st_size > self.max_file_size
        ):
            raise ToolError(f"文件大小超过限制 ({self.max_file_size // 1024 // 1024}MB)")

        return str(resolved)

    def validate_directory(self, dir_path: str) -> str:
        """校验目录路径是否在白名单内。"""
        resolved = self._resolve(dir_path)

        if not self._is_allowed(resolved):
            raise ToolError(f"目录 '{dir_path}'（解析为 '{resolved}'）不在允许的目录范围内")

        if self._is_blocked(resolved):
            raise ToolError(f"目录 '{dir_path}' 被安全策略阻止")

        return str(resolved)

    def _is_blocked(self, resolved: Path) -> bool:
        """检查路径是否命中黑名单。

        - 以 "/" 开头的模式按 POSIX 绝对路径前缀匹配（如 /etc、/sys）
        - 其余模式按路径段匹配（不区分大小写，含 .env.local 这类变体），
          避免 "Library" 误伤 "MyLibrary" 这类目录
        """
        parts = [p.casefold() for p in resolved.parts]
        posix = resolved.as_posix()
        for pattern in self.blocked_patterns:
            if pattern.startswith("/"):
                if posix == pattern or posix.startswith(pattern + "/"):
                    return True
                continue
            p = pattern.casefold()
            if any(part == p or part.startswith(p + ".") for part in parts):
                return True
        return False

    def _is_allowed(self, resolved: Path) -> bool:
        """检查路径是否允许访问。

        未配置白名单（allowed_dirs 为空）时不做目录限制，返回 True；
        配置白名单后按前缀匹配，允许目录下的所有子目录/文件。
        """
        if not self.allowed_dirs:
            return True
        for allowed in self.allowed_dirs:
            try:
                if resolved.is_relative_to(allowed):
                    return True
            except ValueError:
                continue
        return False


# 全局单例
path_guard = PathGuard()
