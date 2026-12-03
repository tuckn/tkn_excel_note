"""Descriptions kept between exports, found by what the AI was given and asked.

An export has no note of its own to keep descriptions in, so finished ones are saved
here: a sheet under the key of its content and generation settings, and a workbook
summary under the key of the sheet descriptions it was made from. Neither key holds the
workbook's path, so another file with the same sheet finds the same description.

Several exports may use one folder at a time. An entry is written under a temporary
name and renamed into place, and is taken out of the way by a rename before it is
deleted, so no run reads a half-written or half-deleted entry under its key. Only
folders holding this tool's record are ever removed or replaced.
"""

from __future__ import annotations

import contextlib
import functools
import hashlib
import json
import logging
import os
import re
import shutil
import time
import uuid
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any, TypeVar, cast

from . import paths

ENTRY = "entry.json"
SCHEMA = 1
GENERATOR = "tkn-excel-note export"
KEEP_DAYS = 30
SHEETS, OVERVIEWS, BOOK_BRIEFS = "sheets", "overviews", "book-briefs"
# <key>, with -s<sheet id> for a sheet.
ENTRY_NAME = re.compile(r"[0-9a-f]{64}(?:-s[0-9]+)?")
# The files a generation saves: its AI output, its evidence and its numbered images.
FILE_NAME = re.compile(r"output\.json|evidence\.json|[0-9]{3,}\.png")
# Where a generation's files sit below a note: img/<workbook>/sheet-<id>/<generation>.
RELATIVE_DIR = re.compile(r"img/[0-9a-f]{20}/sheet-([0-9]+)/[0-9a-f]{12}-[0-9a-f]{8}")
# Folders being written or replaced; one left by a stopped run is removed after a day.
WORKING_NAME = re.compile(r"\.(?:tmp|old)-[0-9a-f]{32}")

Result = TypeVar("Result")


def default_root() -> Path:
    return paths.cache_root() / "export"


def _sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _tolerant(default: Any) -> Callable[[Callable[..., Result]], Callable[..., Result]]:
    """Make a cache that cannot be reached count as empty, instead of stopping the export."""

    def wrap(method: Callable[..., Result]) -> Callable[..., Result]:
        @functools.wraps(method)
        def call(self: DescriptionCache, *args: Any, **kwargs: Any) -> Result:
            try:
                return method(self, *args, **kwargs)
            except OSError as exc:
                self.logger.warning("Saved descriptions are not available: %s", exc)
                return cast(Result, default)

        return call

    return wrap


@dataclass(frozen=True)
class SavedSheet:
    """A saved sheet description, with the paths its files have below a note."""

    relative_dir: Path
    record: dict[str, Any]
    images: list[dict[str, Any]]
    assets: dict[str, str]
    output_sha256: str
    text_only: bool


class DescriptionCache:
    """Saved descriptions below `root`. With `read` off, nothing saved is used and what
    is generated replaces it."""

    def __init__(self, root: Path, logger: logging.Logger, *, read: bool = True) -> None:
        # The folder may be reached through a link; what is inside it may not be one.
        self.root = Path(os.path.realpath(root))
        self.logger = logger
        self.read = read

    def _folder(self, kind: str) -> Path | None:
        """The folder of one kind of entry, unless a link would lead out of the cache."""
        folder = self.root / kind
        # Compared in one spelling: Windows answers \\?\C:\... only for a long path.
        real = paths.plain_path(Path(os.path.realpath(folder)))
        if os.path.normcase(str(real)) != os.path.normcase(str(paths.plain_path(folder))):
            self.logger.warning(
                "Saved descriptions are not used: %s is reached through a link.", folder
            )
            return None
        return folder

    def _owned(self, folder: Path) -> dict[str, Any] | None:
        """The record of an entry this tool wrote; None for anything else."""
        record = folder / ENTRY
        if paths.is_link(folder) or paths.is_link(record) or not record.is_file():
            return None
        try:
            entry = json.loads(record.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        if (
            not isinstance(entry, dict)
            or entry.get("schema") != SCHEMA
            or entry.get("generator") != GENERATOR
            or not isinstance(entry.get("files"), dict)
        ):
            return None
        return entry

    def _files(self, folder: Path, key: str) -> tuple[dict[str, Any], dict[str, bytes]] | None:
        """An entry's record and files, once it is the one saved for `key` and each file
        matches its recorded hash."""
        entry = self._owned(folder)
        if entry is None or entry.get("key") != key:
            return None
        contents: dict[str, bytes] = {}
        for name, checksum in entry["files"].items():
            if not isinstance(name, str) or FILE_NAME.fullmatch(name) is None:
                return None
            path = folder / name
            if paths.is_link(path) or not path.is_file():
                return None
            try:
                contents[name] = path.read_bytes()
            except OSError:
                return None
            if _sha256(contents[name]) != checksum:
                return None
        return entry, contents

    def _sheet(self, key: str, sheet_id: str) -> tuple[SavedSheet, dict[str, bytes]] | None:
        folder = self._folder(SHEETS)
        if folder is None:
            return None
        found = self._files(folder / f"{key}-s{sheet_id}", key)
        if found is None:
            return None
        entry, contents = found
        relative = entry.get("relativeDir")
        match = RELATIVE_DIR.fullmatch(relative) if isinstance(relative, str) else None
        if match is None or match.group(1) != sheet_id or entry.get("sheetId") != sheet_id:
            return None
        try:
            record = json.loads(contents["output.json"].decode("utf-8"))
            evidence = json.loads(contents["evidence.json"].decode("utf-8"))
        except (KeyError, ValueError):
            return None
        if (
            not isinstance(record, dict)
            or not isinstance(record.get("data"), dict)
            or not all(
                isinstance(record.get(field), str)
                for field in ("snapshotSha256", "generatedAt", "provider")
            )
            or not isinstance(record.get("model"), str | None)
        ):
            return None
        images = evidence.get("images") if isinstance(evidence, dict) else None
        if not isinstance(images, list):
            return None
        assets: dict[str, str] = {}
        for image in images:
            name = image.get("image") if isinstance(image, dict) else None
            if (
                not isinstance(name, str)
                or name not in contents
                or image.get("relativePath") != f"{relative}/{name}"
                or not isinstance(image.get("range"), str)
                or "overview" not in image
            ):
                return None
            assets[f"{relative}/{name}"] = _sha256(contents[name])
        text_only = entry.get("textOnly") is True
        # A sheet described with Excel has at least one image; one without Excel has none.
        if bool(assets) == text_only:
            return None
        saved = SavedSheet(
            Path(str(relative)),
            record,
            images,
            assets,
            _sha256(contents["output.json"]),
            text_only,
        )
        return saved, contents

    @_tolerant(None)
    def find_sheet(self, key: str, sheet_id: str) -> SavedSheet | None:
        """A saved sheet description the next export would use, without copying it."""
        found = self._sheet(key, sheet_id) if self.read else None
        # That export first removes what was not used for long.
        if found is None or self._unused(self.root / SHEETS / f"{key}-s{sheet_id}", KEEP_DAYS):
            return None
        return found[0]

    @_tolerant(None)
    def restore_sheet(self, key: str, sheet_id: str, note_dir: Path) -> SavedSheet | None:
        """Copy a saved sheet description's files below `note_dir`; None when there is
        none to use."""
        found = self._sheet(key, sheet_id) if self.read else None
        if found is None:
            return None
        saved, contents = found
        destination = note_dir / saved.relative_dir
        try:
            destination.mkdir(parents=True, exist_ok=False)
        except OSError:
            return None
        try:
            for name, data in contents.items():
                (destination / name).write_bytes(data)
        except OSError:
            shutil.rmtree(destination, ignore_errors=True)
            return None
        self._used(self.root / SHEETS / f"{key}-s{sheet_id}")
        return saved

    @_tolerant(False)
    def save_sheet(
        self,
        key: str,
        sheet_id: str,
        source: Path,
        relative_dir: Path,
        *,
        text_only: bool,
        replace: bool = False,
    ) -> bool:
        """Keep the files of a finished generation (images, evidence and AI output).

        `replace` puts it in place of a saved description that could not be used.
        Returns whether a description for the key is saved now.
        """
        contents = {
            path.name: path.read_bytes()
            for path in source.iterdir()
            if path.is_file() and FILE_NAME.fullmatch(path.name)
        }
        if not {"output.json", "evidence.json"} <= set(contents):
            return False
        return self._save(
            SHEETS,
            f"{key}-s{sheet_id}",
            contents,
            {
                "key": key,
                "sheetId": sheet_id,
                "relativeDir": relative_dir.as_posix(),
                **({"textOnly": True} if text_only else {}),
            },
            lambda: self._sheet(key, sheet_id) is not None,
            replace,
        )

    def _overview(self, key: str) -> tuple[dict[str, Any], str] | None:
        folder = self._folder(OVERVIEWS)
        if folder is None:
            return None
        found = self._files(folder / key, key)
        if found is None:
            return None
        try:
            saved = json.loads(found[1]["output.json"].decode("utf-8"))
        except (KeyError, ValueError):
            return None
        if (
            not isinstance(saved, dict)
            or not isinstance(saved.get("output"), dict)
            or not isinstance(saved.get("generatedAt"), str)
        ):
            return None
        return saved["output"], saved["generatedAt"]

    @_tolerant(None)
    def overview(self, key: str) -> tuple[dict[str, Any], str] | None:
        """Saved AI output of a workbook summary, and when it was generated."""
        found = self._overview(key) if self.read else None
        if found is not None:
            self._used(self.root / OVERVIEWS / key)
        return found

    @_tolerant(False)
    def save_overview(
        self, key: str, output: dict[str, Any], generated_at: str, *, replace: bool = False
    ) -> bool:
        data = json.dumps(
            {"output": output, "generatedAt": generated_at}, ensure_ascii=False, indent=2
        ).encode("utf-8")
        return self._save(
            OVERVIEWS,
            key,
            {"output.json": data},
            {"key": key},
            lambda: self._overview(key) is not None,
            replace,
        )

    @_tolerant(None)
    def book_brief(self, key: str, *, preview: bool = False) -> dict[str, Any] | None:
        """An overview answer, or the actual image selection and cropped ranges."""
        folder = self._folder(BOOK_BRIEFS) if self.read else None
        if folder is None or self._unused(folder / key, KEEP_DAYS):
            return None
        found = self._files(folder / key, key)
        if found is None:
            return None
        try:
            record = json.loads(found[1]["output.json"])
        except (ValueError, KeyError):
            return None
        if not isinstance(record, dict):
            return None
        if "output" in record:
            if not isinstance(record["output"], dict) or not all(
                isinstance(record.get(field), str)
                for field in ("generatedAt", "provider", "snapshotSha256")
            ):
                return None
            if not isinstance(record.get("model"), str | None):
                return None
        else:
            names = record.get("imageSheets")
            if not isinstance(names, list) or not all(isinstance(name, str) for name in names):
                return None
            partial = record.get("partialImageRanges", {})
            if not isinstance(partial, dict) or not all(
                name in names and isinstance(address, str) and address
                for name, address in partial.items()
            ):
                return None
        if not preview:
            self._used(folder / key)
        return record

    @_tolerant(False)
    def save_book_brief(self, key: str, record: dict[str, Any]) -> bool:
        return self._save(
            BOOK_BRIEFS,
            key,
            {"output.json": json.dumps(record, ensure_ascii=False).encode()},
            {"key": key},
            lambda: self.book_brief(key) is not None,
            replace=True,
        )

    def _used(self, folder: Path) -> None:
        # The entry's modification time is when it was last used; prune() goes by it.
        with contextlib.suppress(OSError):
            os.utime(folder / ENTRY)

    def _unused(self, folder: Path, days: int) -> bool:
        try:
            return (folder / ENTRY).stat().st_mtime < time.time() - days * 86400
        except OSError:
            return False

    def _removable(self, folder: Path) -> bool:
        """Whether a folder holds this tool's record and nothing but the files it lists."""
        entry = self._owned(folder)
        if entry is None:
            return False
        try:
            return all(
                (path.name == ENTRY or path.name in entry["files"])
                and path.is_file()
                and not paths.is_link(path)
                for path in folder.iterdir()
            )
        except OSError:
            return False

    def _aside(self, folder: Path) -> Path | None:
        """Take an entry of this tool out of the way under a working name; None if not."""
        if not self._removable(folder):
            return None
        moved = folder.with_name(f".old-{uuid.uuid4().hex}")
        try:
            folder.rename(moved)
        except OSError:
            return None
        # A working folder is cleared a day after this, not after its last change.
        with contextlib.suppress(OSError):
            os.utime(moved)
        return moved

    def _save(
        self,
        kind: str,
        name: str,
        contents: dict[str, bytes],
        fields: dict[str, Any],
        usable: Callable[[], bool],
        replace: bool,
    ) -> bool:
        parent = self._folder(kind)
        if parent is None:
            return False
        final = parent / name
        temporary = parent / f".tmp-{uuid.uuid4().hex}"
        entry = {
            "schema": SCHEMA,
            "generator": GENERATOR,
            **fields,
            "files": {file: _sha256(data) for file, data in contents.items()},
        }
        try:
            temporary.mkdir(parents=True)
            # The record comes first, so a folder left by a stopped run is known as ours.
            (temporary / ENTRY).write_text(
                json.dumps(entry, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            for file, data in contents.items():
                (temporary / file).write_bytes(data)
            earlier: Path | None = None
            if os.path.lexists(final):
                # Another run may have saved the same description meanwhile; that one
                # is kept, unless this run was asked to replace what is saved.
                if self.read and not replace and usable():
                    return True
                earlier = self._aside(final)
                if earlier is None:
                    self.logger.warning(
                        "Could not save the description for reuse: %s is not a description "
                        "saved by this tool, or holds other files. Remove it to save "
                        "descriptions there again.",
                        final,
                    )
                    return False
            try:
                temporary.rename(final)
            except OSError:
                # What was saved before goes back; if even that fails, it stays under
                # its working name, where it can still be found for a day.
                if earlier is not None:
                    with contextlib.suppress(OSError):
                        earlier.rename(final)
                raise
            if earlier is not None:
                shutil.rmtree(earlier, ignore_errors=True)
            return True
        except OSError as exc:
            # Losing the race to another run that saved the same description is fine.
            if usable():
                return True
            self.logger.warning("Could not save the description for reuse: %s", exc)
            return False
        finally:
            if temporary.exists():
                shutil.rmtree(temporary, ignore_errors=True)

    @_tolerant(0)
    def prune(self, days: int = KEEP_DAYS, *, briefs_only: bool = False) -> int:
        """Remove descriptions not used for `days` days; returns how many were removed.

        Only folders with this tool's record are removed, never anything a link leads to.
        """
        removed = 0
        for kind in ((BOOK_BRIEFS,) if briefs_only else (SHEETS, OVERVIEWS, BOOK_BRIEFS)):
            parent = self._folder(kind)
            if parent is None or not parent.is_dir():
                continue
            for child in list(parent.iterdir()):
                if paths.is_link(child) or not child.is_dir():
                    continue
                if WORKING_NAME.fullmatch(child.name):
                    with contextlib.suppress(OSError):
                        if child.stat().st_mtime >= time.time() - 86400:
                            continue
                        if self._removable(child):
                            shutil.rmtree(child, ignore_errors=True)
                        else:
                            child.rmdir()  # Only an empty one: nothing shows it is ours.
                elif ENTRY_NAME.fullmatch(child.name) and self._unused(child, days):
                    moved = self._aside(child)
                    if moved is None:
                        continue
                    if not self._unused(moved, days):
                        # Another run used it between the check and the move.
                        with contextlib.suppress(OSError):
                            moved.rename(child)
                        continue
                    shutil.rmtree(moved, ignore_errors=True)
                    removed += 1
        return removed
