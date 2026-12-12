"""Stable application-owned path resolution."""

from __future__ import annotations

import os
import re
import stat
import sys
import tempfile
from pathlib import Path

APPLICATION_ID = "excel_note"


def app_root() -> Path:
    return Path.home() / ".tkn" / APPLICATION_ID


def global_config_path() -> Path:
    return app_root() / "config.yaml"


def project_config_path(cwd: Path) -> Path:
    return cwd / ".tkn" / APPLICATION_ID / "config.yaml"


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


def real_path(path: Path) -> Path:
    r"""`path.resolve()` in one spelling, whatever the length of the path.

    Windows answers `\\?\C:\...` for a path longer than MAX_PATH and `C:\...` for a
    shorter one, so a long file would not compare as inside its own, shorter folder.
    """
    return plain_path(path.resolve())


def is_extended(path: Path) -> bool:
    r"""Whether a path is spelled `\\?\...`, which Windows takes at any length."""
    return str(path).startswith("\\\\?\\")


def plain_path(path: Path) -> Path:
    r"""A path without the `\\?\` or `\\?\UNC\` spelling of a drive or share."""
    text = str(path)
    if text.startswith("\\\\?\\UNC\\"):
        return Path("\\\\" + text[8:])
    if re.match(r"\\\\\?\\[A-Za-z]:\\", text):
        return Path(text[4:])
    return path


def windows_length(path: Path) -> int:
    """The length Windows counts for a path: UTF-16 code units, not characters."""
    return len(str(path).encode("utf-16-le", "surrogatepass")) // 2


def is_inside(path: Path, folder: Path) -> bool:
    """Whether `path` really lies in `folder` (or is it), after following links."""
    return real_path(path).is_relative_to(real_path(folder))


# Windows without long path support: a file path of at most 259 characters, and a
# folder path of at most 247, so that a file name still fits in it.
WINDOWS_FILE_PATH = 259
WINDOWS_FOLDER_PATH = 247


def long_paths_refused() -> bool:
    """Whether this system refuses paths longer than the classic Windows limits."""
    if sys.platform != "win32":
        return False
    import winreg

    try:
        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\CurrentControlSet\Control\FileSystem"
        ) as key:
            return bool(winreg.QueryValueEx(key, "LongPathsEnabled")[0] != 1)
    except OSError:
        return True


def temporary_root() -> Path:
    return Path(tempfile.gettempdir()) / APPLICATION_ID
