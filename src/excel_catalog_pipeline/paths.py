"""Stable application-owned path resolution."""

from __future__ import annotations

import os
import stat
import tempfile
from pathlib import Path

APPLICATION_ID = "excel_note"


def app_root() -> Path:
    return Path.home() / ".tkn" / APPLICATION_ID


def global_config_path() -> Path:
    return app_root() / "config.yaml"


def state_root() -> Path:
    return app_root() / "state"


def state_path() -> Path:
    return state_root() / "sync-state.json"


def runs_root() -> Path:
    return state_root() / "runs"


def cache_root() -> Path:
    if os.name == "nt":
        return Path.home() / ".cache" / APPLICATION_ID
    return Path(os.environ.get("XDG_CACHE_HOME", Path.home() / ".cache")) / APPLICATION_ID


def is_link(path: Path) -> bool:
    """Whether `path` is a symbolic link or a junction."""
    if path.is_symlink():
        return True
    # Path.is_junction() needs Python 3.12; the reparse tag also works on 3.11.
    # Only Windows defines the tag, and other systems have no junctions.
    mount_point = getattr(stat, "IO_REPARSE_TAG_MOUNT_POINT", None)
    if mount_point is None:
        return False
    try:
        tag = getattr(path.lstat(), "st_reparse_tag", 0)
    except OSError:
        return False
    return bool(tag == mount_point)


def temporary_root() -> Path:
    return Path(tempfile.gettempdir()) / APPLICATION_ID
