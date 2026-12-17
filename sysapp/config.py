# -*- coding: utf-8 -*-
"""Configuration loader for سيستم التحريات."""

import json
from pathlib import Path
from typing import Any, Dict, List, Optional

DEFAULT_SITES = ["الموقع %d" % i for i in range(1, 10)]


class AppConfig(object):
    """Application configuration with resolved paths."""

    def __init__(
        self,
        base_dir: Path,
        data_dir: Path,
        templates_dir: Path,
        state_dir: Path,
        logs_dir: Path,
        host: str,
        port: int,
        auto_open_browser: bool,
        sites: List[str],
    ) -> None:
        self.base_dir = base_dir
        self.data_dir = data_dir
        self.templates_dir = templates_dir
        self.state_dir = state_dir
        self.logs_dir = logs_dir
        self.host = host
        self.port = port
        self.auto_open_browser = auto_open_browser
        self.sites = sites

    @property
    def passwords_root(self) -> Path:
        return self.data_dir / "كلمة السر"

    @property
    def passwords_history_file(self) -> Path:
        return self.state_dir / "passwords_history.json"

    @property
    def extra_words_file(self) -> Path:
        return self.state_dir / "extra_words.json"

    @property
    def imports_archive_dir(self) -> Path:
        return self.state_dir / "imports"


def _resolve_path(base_dir: Path, raw: str) -> Path:
    p = Path(raw)
    if p.is_absolute():
        return p
    return (base_dir / p).resolve()


def load_config(
    config_path: Optional[Path] = None,
    data_dir_override: Optional[Path] = None,
    state_dir_override: Optional[Path] = None,
    logs_dir_override: Optional[Path] = None,
) -> AppConfig:
    """Load config.json from repo root (or given path) with safe defaults."""
    base_dir = Path(__file__).resolve().parent.parent
    cfg_file = config_path if config_path is not None else (base_dir / "config.json")

    raw: Dict[str, Any] = {}
    if cfg_file.exists():
        with cfg_file.open("r", encoding="utf-8") as f:
            raw = json.load(f)

    data_dir = data_dir_override if data_dir_override is not None else _resolve_path(base_dir, str(raw.get("data_dir", "./data")))
    templates_dir = _resolve_path(base_dir, str(raw.get("templates_dir", "./templates")))
    state_dir = state_dir_override if state_dir_override is not None else _resolve_path(base_dir, str(raw.get("state_dir", "./state")))
    logs_dir = logs_dir_override if logs_dir_override is not None else _resolve_path(base_dir, str(raw.get("logs_dir", "./logs")))
    host = str(raw.get("host", "127.0.0.1"))
    port = int(raw.get("port", 8765))
    auto_open = bool(raw.get("auto_open_browser", True))
    sites = [str(s) for s in raw.get("sites", DEFAULT_SITES)]
    if len(sites) != 9:
        sites = list(DEFAULT_SITES)

    return AppConfig(
        base_dir=base_dir,
        data_dir=data_dir,
        templates_dir=templates_dir,
        state_dir=state_dir,
        logs_dir=logs_dir,
        host=host,
        port=port,
        auto_open_browser=auto_open,
        sites=sites,
    )
