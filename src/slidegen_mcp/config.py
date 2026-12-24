"""Runtime configuration sourced from environment variables."""

from __future__ import annotations

import logging
import os
from dataclasses import dataclass

logger = logging.getLogger(__name__)


def _parse_bool_flag(name: str, default: bool) -> bool:
    raw = os.environ.get(name)
    if raw is None:
        return default
    val = raw.strip().lower()
    if val in ("on", "true", "1", "yes"):
        return True
    if val in ("off", "false", "0", "no"):
        return False
    logger.warning("Invalid value %r for %s; using default %s", raw, name, default)
    return default


def _parse_tool_mode() -> str:
    raw = os.environ.get("SLIDEGEN_TOOL_MODE", "catalog").strip().lower()
    if raw in ("catalog", "full"):
        return raw
    logger.warning("Invalid SLIDEGEN_TOOL_MODE=%r; using 'catalog'", raw)
    return "catalog"


def _parse_positive_int(name: str, default: int) -> int:
    raw = os.environ.get(name)
    if raw is None:
        return default
    try:
        v = int(raw.strip())
        if v > 0:
            return v
    except ValueError:
        pass
    logger.warning("Invalid value %r for %s; using default %d", raw, name, default)
    return default


def _parse_positive_float(name: str, default: float) -> float:
    raw = os.environ.get(name)
    if raw is None:
        return default
    try:
        v = float(raw.strip())
        if v > 0:
            return v
    except ValueError:
        pass
    logger.warning("Invalid value %r for %s; using default %s", raw, name, default)
    return default


@dataclass(frozen=True)
class Config:
    tool_mode: str
    layout_checks: bool
    font_warnings: bool
    auto_font_substitute: bool
    max_undo_snapshots: int
    download_timeout: float
    icon_base_url: str
    icon_metadata_url: str
    prefer_renderer: str
    skills_enabled: bool

    @classmethod
    def from_env(cls) -> Config:
        return cls(
            tool_mode=_parse_tool_mode(),
            layout_checks=_parse_bool_flag("SLIDEGEN_LAYOUT_CHECKS", True),
            font_warnings=_parse_bool_flag("SLIDEGEN_FONT_WARNINGS", True),
            auto_font_substitute=_parse_bool_flag("SLIDEGEN_AUTO_FONT_SUB", False),
            max_undo_snapshots=_parse_positive_int("SLIDEGEN_MAX_UNDO", 20),
            download_timeout=_parse_positive_float("SLIDEGEN_DOWNLOAD_TIMEOUT", 15.0),
            icon_base_url=os.environ.get(
                "SLIDEGEN_ICON_BASE_URL",
                "https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@0.31.3",
            ).rstrip("/"),
            icon_metadata_url=os.environ.get(
                "SLIDEGEN_ICON_METADATA_URL",
                "https://fonts.google.com/metadata/icons",
            ),
            prefer_renderer=os.environ.get("SLIDEGEN_RENDERER", "auto").strip().lower(),
            skills_enabled=_parse_bool_flag("SLIDEGEN_SKILLS", True),
        )


def get_config() -> Config:
    return Config.from_env()
