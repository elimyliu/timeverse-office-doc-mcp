"""配置管理 - 路径白名单、大小限制、Session、传输方式等。

对应方案 7.4 安全配置 与 9.3 配置参数。
"""

from __future__ import annotations

import os
from pathlib import Path


def _get_project_root() -> Path:
    """获取项目根目录（src 的上一级）。"""
    return Path(__file__).resolve().parent.parent.parent


class ServerConfig:
    """服务运行配置（对应方案 9.3）。"""

    PROJECT_ROOT = _get_project_root()

    # 模板目录
    TEMPLATE_DIR = os.environ.get("OFFICE_TEMPLATES", str(PROJECT_ROOT / "templates"))

    # 相对路径解析基准目录（OFFICE_BASE_DIR 可覆盖，默认项目根目录）
    # 相对路径统一锚定到此目录，避免依赖进程 cwd 导致解析不可预测
    BASE_DIR = os.environ.get("OFFICE_BASE_DIR", str(PROJECT_ROOT))


def _resolve_allowed_dirs() -> list[str]:
    """解析路径白名单。

    未设置 OFFICE_ALLOWED_DIRS 时返回空列表 = 不限制目录（仅黑名单保护，零配置开箱即用）；
    设置后启用严格白名单模式：仅允许所列目录及其子目录，并自动附带基准/模板/启动目录。
    """
    custom = [
        d.strip()
        for d in os.environ.get("OFFICE_ALLOWED_DIRS", "").split(",")
        if d.strip()
    ]
    if not custom:
        return []
    return [*custom, ServerConfig.BASE_DIR, ServerConfig.TEMPLATE_DIR, os.getcwd()]


class SecurityConfig:
    """安全配置（对应方案 7.4）。

    默认采用「黑名单保护」模式，不限制可访问目录，降低零配置使用门槛；
    如需更严格的沙箱，可设置 OFFICE_ALLOWED_DIRS 启用白名单模式（根目录前缀匹配，
    允许目录下的所有子目录与文件，天然覆盖用户动态创建的项目目录）。
    """

    # 路径白名单（可选）：为空表示不限制目录（仅黑名单保护）；
    # 设置 OFFICE_ALLOWED_DIRS 后启用严格白名单模式
    ALLOWED_DIRS: list[str] = _resolve_allowed_dirs()

    # 路径黑名单
    BLOCKED_PATTERNS = [
        ".ssh",
        ".aws",
        ".config",
        ".env",
        "AppData",
        "Library",
        "/etc",
        "/sys",
    ]

    # 表格大小限制（word_add_table / ppt_add_table 的内联表格数据与行列数校验）
    MAX_TABLE_ROWS = int(os.environ.get("OFFICE_MAX_TABLE_ROWS", 5000))
    MAX_TABLE_COLS = int(os.environ.get("OFFICE_MAX_TABLE_COLS", 200))

    # 文本长度限制
    MAX_TEXT_LENGTH = 100000  # 10 万字符

    # 单文件大小限制（字节），100MB
    MAX_FILE_SIZE = int(os.environ.get("OFFICE_MAX_FILE_SIZE", 100 * 1024 * 1024))

    # 允许的文件扩展名
    ALLOWED_EXTENSIONS = {".docx", ".xlsx", ".pptx", ".pdf"}

    # 审计日志脱敏：掩码手机号/邮箱/身份证等敏感字段
    SANITIZE_ENABLED = os.environ.get("SANITIZE_ENABLED", "false").lower() == "true"
    SANITIZE_FIELDS = os.environ.get("SANITIZE_FIELDS", "phone,email,id_card,bank_card").split(",")


def ensure_dirs() -> None:
    """确保运行时目录存在。"""
    Path(ServerConfig.TEMPLATE_DIR).mkdir(parents=True, exist_ok=True)
