"""Independent Excel-to-Markdown conversion without synchronization records."""

from __future__ import annotations

import base64
import contextlib
import hashlib
import io
import json
import logging
import os
import re
import tempfile
import time
import unicodedata
import uuid
import zipfile
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any

import yaml

from .adapters.markdown import NoteError, _render_map, parse_note
from .adapters.ooxml import inspect_workbook, read_core_properties, read_sheets
from .adapters.sheet_text import SheetText, TextOptions, read_sheet_blocks
from .ai_pull import usage_totals
from .config import ConfigError
from .context import run_context
from .context_profiles import load_context_profile
from .context_provider import utc_now
from .context_source import ContextError, sheet_list
from .description_cache import KEEP_DAYS, DescriptionCache, default_root
from .export_layout import MANIFEST, SplitPlan, extraction_body, link, plan_split, split_note
from .generation import resolve_generation
from .models import Action, AppConfig, ProxyNote, SourceConfig, WorkbookInfo
from .note_frontmatter import NOTE_TYPE, ExportDumper
from .note_layout import FRONTMATTER, patch_frontmatter
from .overview import generate_overview, literal, overview_stats, table_cell
from .overview_input import normalized
from .paths import (
    WINDOWS_FILE_PATH,
    WINDOWS_FOLDER_PATH,
    is_extended,
    is_inside,
    long_paths_refused,
    plain_path,
    real_path,
    state_root,
    windows_length,
)
from .paths import is_link as _is_link
from .shared_read import read_shared
from .sheet_layout import arrange_sheets, managed

EXTENSIONS = {".xlsx", ".xlsm"}
# Files export writes into the folder of a split note, besides images and the manifest.
MANIFEST_GENERATOR = "tkn-excel-note export"
GENERATED_FILE = re.compile(r"sheets/[^/\\]+\.md|tables/[^/\\]+\.jsonl|changes\.md|drawings\.jsonl")


# The note while its descriptions are generated, in a temporary folder. Its name is short:
# the output's own name, with the suffix an update adds, could pass the Windows path limit.
STAGED_NOTE = "note.md"

NO_CONTEXT_NOTICE = (
    "No AI descriptions: this note has extracted text only (exported without --context)."
)

# Around the table of a folder's index; the text outside them belongs to its reader.
INDEX_BEGIN = "<!-- excel-catalog:begin workbook-index -->"
INDEX_END = "<!-- excel-catalog:end workbook-index -->"

OVERVIEW_NOTICE = (
    "Overview only: this note has an AI overview of the workbook and extracted text, "
    "without AI descriptions of each sheet (exported with --mode overview)."
)


def _targets(
    input_path: Path, output: Path | None, output_dir: Path | None = None
) -> list[tuple[Path, Path]]:
    if output is not None and output_dir is not None:
        raise ConfigError("--output and --output-dir cannot be combined")
    directory = output_dir.expanduser().absolute() if output_dir is not None else None
    if directory is not None and directory.exists() and not directory.is_dir():
        raise ConfigError("--output-dir must be a folder")
    selected = input_path.expanduser().resolve()
    inside = real_path(selected)
    if selected.is_dir():
        if output is not None:
            raise ConfigError(
                "--output requires one Excel file; use --output-dir for a folder export"
            )
        books = sorted(
            (
                path
                for path in selected.rglob("*")
                if path.is_file()
                and path.suffix.lower() in EXTENSIONS
                and not path.name.startswith("~$")
                and not path.is_symlink()
                and real_path(path).is_relative_to(inside)
            ),
            key=lambda path: path.as_posix().casefold(),
        )
    elif (
        selected.is_file()
        and selected.suffix.lower() in EXTENSIONS
        and not selected.name.startswith("~$")
    ):
        books = [selected]
    else:
        raise ConfigError("Select an existing .xlsx/.xlsm workbook or a folder")
    pairs = []
    for book in books:
        if output is not None:
            target = output.expanduser().absolute()
        elif directory is not None:
            # Keep the folder layout below the input folder and the default note name.
            relative = book.relative_to(selected) if selected.is_dir() else Path(book.name)
            target = directory / relative.with_name(book.name + ".md")
        else:
            target = book.with_name(book.name + ".md")
        if target.suffix.lower() != ".md":
            raise ConfigError("Export output must be a .md file")
        pairs.append((book, target))
    seen: dict[str, str] = {}
    for book, target in pairs:
        # Windows folders ignore case, and linked subfolders can share one real folder,
        # so Foo.xlsx and foo.xlsx (or two linked folders) would write one note.
        try:
            real = real_path(target.parent) / target.name
        except (OSError, RuntimeError):
            real = target  # Reported for this workbook alone when its output is checked.
        key = os.path.normcase(str(real))
        other = seen.setdefault(key, str(book))
        if other != str(book):
            raise ConfigError(f"Workbooks share one export output: {other} and {book}")
    return pairs


def _working_file(folder: Path) -> Path:
    """A name for a file being written in `folder`.

    It is short and does not repeat the name of the file it becomes: a longer one
    would pass the Windows path limit before the file itself does.
    """
    return folder / f".{uuid.uuid4().hex[:8]}.tmp"


def _write_working(folder: Path, data: bytes) -> Path:
    """Write `data` to a new working file in `folder`; a file already there is never touched."""
    while True:
        path = _working_file(folder)
        try:
            stream = path.open("xb")
        except FileExistsError:
            continue  # Someone's file, or another export's working file: take another name.
        try:
            with stream:
                stream.write(data)
        except BaseException:
            path.unlink(missing_ok=True)
            raise
        return path


def _lock_key(name: str) -> str:
    """A note name as file systems that ignore case and composition compare it.

    Windows and most Macs take `Report.md` and `report.md`, or an accented letter written
    as one character or as two, for one file. Where they are two files, the two notes
    share a lock: that only makes one export wait for the other.
    """
    return unicodedata.normalize("NFC", name).casefold()


def _lock_file(target: Path) -> Path:
    """The lock beside a note: as short as a working file, so it fits where the note does.

    Eight letters and digits of a hash (40 bits) keep two notes of one folder apart.
    A name that is not valid text (possible on Linux) is hashed as its bytes.
    """
    digest = hashlib.sha256(_lock_key(target.name).encode("utf-8", "surrogateescape")).digest()
    name = base64.b32encode(digest[:5]).decode("ascii").lower()
    return target.with_name(f".{name}.lock")


def _check_lengths(
    target: Path, folder: Path | None, planned: list[str], sheet_ids: list[str] | None
) -> None:
    """Refuse an export that would write a path too long for this system.

    `sheet_ids` are given when images are written (`--context`). The paths are checked
    as they are passed to the system, so a long folder reached through a short link is
    fine.
    """
    # A path spelled \\?\... is taken at any length, whatever the system's setting.
    if is_extended(target) or not long_paths_refused():
        return
    files = [target, _lock_file(target), _working_file(target.parent)]
    home = target.parent
    if folder is not None:
        home = folder
        files += [folder / MANIFEST, _working_file(folder)]
        for name in planned:
            files += [folder / name, _working_file((folder / name).parent)]
    if sheet_ids:
        # img/<workbook>/sheet-<id>/<generation>/<image, evidence.json or output.json>
        sheet = "sheet-" + max(sheet_ids, key=len)
        files.append(home / "img" / ("0" * 20) / sheet / ("0" * 21) / "evidence.json")
    # Every folder holds a working file, so a folder too long to create is covered too.
    longest = max(files, key=windows_length)
    if windows_length(longest) > WINDOWS_FILE_PATH:
        raise ContextError(
            f"Export would write a path of {windows_length(longest)} characters, and Windows "
            f"takes at most {WINDOWS_FILE_PATH} here: {longest}. Pass the output through "
            "a shorter path (a drive letter or a link close to the folder), or enable "
            "long paths in Windows (LongPathsEnabled)."
        )


def _within(path: Path, root: Path | None) -> bool:
    return root is None or real_path(path).is_relative_to(root)


def _existing_export_target(target: Path, data: bytes) -> ProxyNote:
    try:
        # Decode like read_note, so synchronization and export agree on the type.
        text = data.decode("utf-8-sig")
        if re.match(r"\A---[ \t]*\r?\n---[ \t]*(?:\r?\n|\Z)", text):
            return ProxyNote(target, {}, "")  # Empty Frontmatter is valid.
        return parse_note(target, text)
    except (NoteError, UnicodeDecodeError) as exc:
        # A hand-edited proxy note may no longer parse; do not guess that it is safe.
        raise ContextError(
            "Cannot read the existing Markdown's Frontmatter; it was not replaced"
        ) from exc


def _is_proxy_note(target: Path, data: bytes) -> bool:
    frontmatter = _existing_export_target(target, data).frontmatter
    return str(frontmatter.get("type", "")).casefold() == NOTE_TYPE.casefold() or (
        frontmatter.get("fileKind") == "excelWorkbook"
    )


def _guard_output(
    target: Path, force: bool, root: Path | None = None, *, assets: bool = False
) -> bytes | None:
    if _is_link(target):
        raise ContextError("Export output must not be a symbolic link or junction")
    if not _within(target.parent, root):
        raise ContextError("Export output escapes --output-dir through a link")
    # Only --context writes images; text exports never touch img/.
    if assets and _is_link(target.parent / "img"):
        raise ContextError("Export assets directory must not be a symbolic link or junction")
    for parent in (target.parent, *target.parent.parents):
        if parent.exists():
            if not parent.is_dir():
                raise ContextError("Export output folder is blocked by a file: " + str(parent))
            break
    if target.exists():
        if not target.is_file():
            raise ContextError("Export output is not a file")
        if not force:
            raise ContextError("Markdown already exists; use --force to replace it intentionally")
        # Judge and later compare the same bytes, so a swap in between is detected.
        previous = target.read_bytes()
        if _is_proxy_note(target, previous):
            raise ContextError(
                "Export output is a synchronized proxy note; --force does not replace it"
            )
        return previous
    return None


def _unchanged_output(target: Path, previous: bytes | None) -> None:
    if _is_link(target):
        raise ContextError("Export output changed during generation")
    if previous is None:
        if target.exists():
            raise ContextError("Export output appeared during generation; it was not overwritten")
    elif not target.is_file() or target.read_bytes() != previous:
        raise ContextError("Export output changed during generation; it was not overwritten")


def _text(value: object) -> str:
    return str(value or "").replace("\r\n", "\n").replace("\r", "\n")


@dataclass
class _Rendered:
    text: str  # the note with its managed markers
    sheets: list[dict[str, str]]
    texts: dict[str, SheetText]
    plan: SplitPlan | None  # files of the folder, when the note is split
    all_colors: bool = False  # every text color is marked, not only red
    overview_texts: dict[str, SheetText] = field(default_factory=dict)
    source_text: str = ""  # unabridged, normalized workbook text for overview citations
    content_sheets: list[dict[str, str]] = field(default_factory=list)


def _render_note(
    info: WorkbookInfo,
    data: bytes,
    with_context: bool,
    *,
    marks: bool = True,
    all_colors: bool = False,
    split: bool = False,
    overview: bool = False,
    sheet_names: list[str] | None = None,
) -> _Rendered:
    sheets = sheet_list(data)
    selected_names = set(sheet_names or [])
    content_sheets = [
        sheet
        for sheet in sheets
        if sheet["state"] == "visible" or sheet["name"] in selected_names
    ]
    source_values: list[str] | None = [] if overview else None
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        options = TextOptions(marks=marks, all_colors=all_colors, line_breaks=True, tables=True)
        # The evidence and the citation corpus must stay byte-for-byte compatible with
        # saved overviews. Do not reconstruct either from the presentation text.
        overview_texts = {}
        if overview:
            overview_texts = read_sheet_blocks(
                archive, content_sheets, replace(options, overview_connectors=True),
                source_values=source_values,
            )
        texts = read_sheet_blocks(
            archive, content_sheets, replace(options, structure=True, drawing_records=split),
            content_ranges={
                sheet["name"]: info.sheet_inventory[sheet["id"]].content_range
                for sheet in content_sheets if sheet["id"] in info.sheet_inventory
            },
        )
    plan = plan_split(sheets, texts) if split else None
    worksheet_names = [
        sheet["name"] for sheet in sheets if sheet["part"].startswith("xl/worksheets/")
    ]
    content_names = {sheet["name"] for sheet in content_sheets}
    frontmatter: dict[str, Any] = {
        "type": "ExcelExport",
        "schemaVersion": "3.0",
        "title": info.core.get("title") or info.path.stem,
        "subject": info.core.get("subject", ""),
        "author": info.core.get("creator", ""),
        "lastModifiedBy": info.core.get("lastModifiedBy", ""),
        "keywords": info.core.get("keywords", ""),
        "categories": info.core.get("category", ""),
        "comments": info.core.get("description", ""),
        "sourceFileName": info.path.name,
        "sourceFullPath": str(info.path),
        "sourceCreated": info.core.get("created", ""),
        "sourceModified": info.core.get("modified", ""),
        "sourceSnapshotSha256": hashlib.sha256(data).hexdigest(),
        "generatedAt": utc_now(),
        "generationMethod": "context" if with_context else "text",
        "contextStatus": "not-generated",
        "layout": "split" if split else "single",
        "extractedSheets": [
            name
            for name in worksheet_names
            if name in content_names and texts[name].status != "unavailable"
        ],
        "unsupportedSheets": [
            sheet["name"] for sheet in sheets if sheet["name"] not in worksheet_names
        ],
    }
    lines = [
        "# " + _text(frontmatter["title"]).replace("\n", " "),
        "",
        *([] if with_context else [OVERVIEW_NOTICE if overview else NO_CONTEXT_NOTICE, ""]),
        "<!-- excel-catalog:begin workbook-map -->",
        "## Workbook Map",
        "",
        _render_map(info, drawing_ranges={name: t.range_with_drawings for name, t in texts.items()}),
        "<!-- excel-catalog:end workbook-map -->",
        "",
    ]
    # Sheet files are two folders below the tables' folder.
    files = plan.table_links("../") if plan is not None else None
    for sheet in sheets:
        if sheet["state"] != "visible" and sheet["name"] not in content_names:
            body = "Extraction omitted because worksheet is hidden by default."
        else:
            body = (
                extraction_body(
                    texts[sheet["name"]], marks=marks, files=files, all_colors=all_colors
                )
                if sheet["name"] in worksheet_names
                else "Extraction unavailable for this sheet type."
            )
        lines.extend([managed("sheet-text-" + sheet["id"], "#### Extracted Text\n\n" + body), ""])
    header = yaml.dump(
        frontmatter, Dumper=ExportDumper, allow_unicode=True, sort_keys=False, width=1000
    )
    text = "---\n" + header + "---\n\n" + arrange_sheets("\n".join(lines), sheets)
    corpus = "\n".join(normalized(value) for value in source_values if value) if source_values else ""
    return _Rendered(
        text, sheets, texts, plan, all_colors, overview_texts, corpus, content_sheets
    )


def _split_folder(target: Path) -> Path:
    """Folder of a split export: the index name with `.d` in place of `.md`."""
    return target.with_name(target.name[: -len(target.suffix)] + ".d")


def _manifest(folder: Path) -> dict[str, set[str]] | None:
    """SHA-256 values export recorded for each file it wrote into the folder.

    None when the folder has no manifest that export wrote. Paths are case-folded, since
    Windows folders take `Data.md` and `DATA.md` for one file. A file may have two values
    while an export is under way: the one it had, and the one it is getting.
    """
    try:
        saved = json.loads((folder / MANIFEST).read_text(encoding="utf-8"))
        if saved["generator"] != MANIFEST_GENERATOR:
            return None
        known: dict[str, set[str]] = {}
        for path, values in saved["files"].items():
            known.setdefault(path.casefold(), set()).update(
                value for value in values if isinstance(value, str)
            )
        return known
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        return None


def _as_written(folder: Path, path: str, known: dict[str, set[str]]) -> bool:
    """Whether the file is still what export wrote; an absent file counts as such."""
    target = folder / path
    if _is_link(target) or _is_link(target.parent):
        return False
    if not target.exists():
        return True
    return target.is_file() and hashlib.sha256(target.read_bytes()).hexdigest() in known.get(
        path.casefold(), ()
    )


def _guard_folder(
    folder: Path, force: bool, root: Path | None, paths: list[str]
) -> dict[str, set[str]]:
    """Refuse a folder, or files in it, that export did not write or that changed since.

    Returns what the folder's manifest records, for the files export may replace.
    """
    if _is_link(folder):
        raise ContextError("Export folder must not be a symbolic link or junction")
    if not folder.exists():
        return {}
    if not folder.is_dir():
        raise ContextError("Export folder is blocked by a file: " + str(folder))
    if not _within(folder, root):
        raise ContextError("Export output escapes --output-dir through a link")
    if not force:
        raise ContextError("Export folder already exists; use --force to replace its files")
    for name in ("sheets", "tables", "img", MANIFEST):
        if _is_link(folder / name):
            raise ContextError("Export folder must not hold symbolic links or junctions")
    known = _manifest(folder)
    if known is None:
        if any(folder.iterdir()):
            raise ContextError(
                "Export folder has no manifest.json written by export, so its files may "
                "not be from export; it was not changed"
            )
        return {}
    for path in paths:
        if not _as_written(folder, path, known):
            raise ContextError(
                "Export folder holds a file that export did not write, or that was changed "
                "since: " + path
            )
    return known


def _record(folder: Path, files: dict[str, list[str]]) -> None:
    if _is_link(folder / MANIFEST):
        raise ContextError("Export folder must not hold symbolic links or junctions")
    record = json.dumps(
        {"schemaVersion": "1.0", "generator": MANIFEST_GENERATOR, "files": files},
        ensure_ascii=False,
        indent=2,
        sort_keys=True,
    )
    temporary = _write_working(folder, (record + "\n").encode("utf-8"))
    try:
        target = folder / MANIFEST
        if target.exists():
            temporary.replace(target)
        else:
            try:
                _create(temporary, target, temporary.read_bytes())
            except FileExistsError:
                raise ContextError(
                    "manifest.json appeared in the export folder during export; it was "
                    "not replaced"
                ) from None
    finally:
        temporary.unlink(missing_ok=True)


def _file_hash(path: Path) -> str | None:
    try:
        return hashlib.sha256(path.read_bytes()).hexdigest()
    except OSError:
        return None


def _same_file(first: Path, second: Path) -> bool:
    try:
        return os.path.samefile(first, second)
    except OSError:
        return False


def _create(temporary: Path, destination: Path, data: bytes) -> None:
    """Put a complete new file in place; a file that appeared meanwhile is never replaced."""
    try:
        os.link(temporary, destination)
    except FileExistsError:
        raise
    except OSError:
        # No hard links on this file system: create the file itself, still exclusively.
        with destination.open("xb") as stream:
            try:
                stream.write(data)
            except BaseException:
                # The file is this call's own, so an incomplete one is not left behind.
                stream.close()
                destination.unlink(missing_ok=True)
                raise


@dataclass
class _FolderWrite:
    """What a split export changed in its folder, to finish it or to take it back."""

    known: dict[str, set[str]]  # the manifest before this export
    names: dict[str, str] = field(default_factory=dict)  # case-folded path to saved path
    replaced: dict[str, bytes] = field(default_factory=dict)  # earlier content by path
    created: list[str] = field(default_factory=list)
    written: dict[str, str] = field(default_factory=dict)  # SHA-256 this export wrote, by path


def _saved_names(folder: Path) -> dict[str, str]:
    """Paths as the manifest spells them, by case-folded path."""
    try:
        saved = json.loads((folder / MANIFEST).read_text(encoding="utf-8"))["files"]
        return {path.casefold(): path for path in saved}
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        return {}


def _write_folder(
    folder: Path, files: dict[str, str], root: Path | None, force: bool
) -> _FolderWrite:
    """Write the files of a split export; `_finish_folder` completes it.

    The folder is checked again here, under the lock, because generation takes long.
    """
    state = _FolderWrite(_guard_folder(folder, force, root, list(files)))
    folder.mkdir(exist_ok=True)
    if _is_link(folder) or not _within(folder, root):
        raise ContextError("Export output escapes --output-dir through a link")
    home = real_path(folder)
    state.names = _saved_names(folder) if state.known else {}
    contents = {path: text.encode("utf-8") for path, text in files.items()}
    # Record what each file is getting before writing it, beside what it had, so an
    # interrupted export leaves no file that the next one would take for someone else's.
    pending = {state.names.get(path, path): sorted(values) for path, values in state.known.items()}
    for path, data in contents.items():
        earlier = state.known.get(path.casefold(), set())
        pending.pop(state.names.get(path.casefold(), path), None)
        pending[path] = sorted({*earlier, hashlib.sha256(data).hexdigest()})
    _record(folder, pending)
    try:
        for path, data in contents.items():
            destination = folder / path
            if _is_link(destination.parent):
                raise ContextError("Export folder must not hold symbolic links or junctions")
            destination.parent.mkdir(exist_ok=True)
            if not real_path(destination).is_relative_to(home):
                raise ContextError("Export files escape their folder")
            if destination.exists():
                if not _as_written(folder, path, state.known):
                    raise ContextError("Export folder file changed during export: " + path)
                state.replaced[path] = destination.read_bytes()
            else:
                state.created.append(path)
            temporary = _write_working(destination.parent, data)
            try:
                if path in state.replaced:
                    temporary.replace(destination)
                else:
                    try:
                        _create(temporary, destination, data)
                    except FileExistsError:
                        state.created.remove(path)
                        raise ContextError(
                            "A file appeared in the export folder during export; it was "
                            "not replaced: " + path
                        ) from None
                state.written[path] = hashlib.sha256(data).hexdigest()
            finally:
                temporary.unlink(missing_ok=True)
    except BaseException:
        _restore_folder(folder, state)
        raise
    return state


def _restore_folder(folder: Path, state: _FolderWrite) -> None:
    """Put the folder's files back as they were, when the export cannot be completed.

    The index still describes the earlier files, so it must keep finding them. Only a
    file that is still what this export wrote is taken back; one that someone saved
    since is left as it is.
    """
    complete = True
    for path, written in state.written.items():
        target = folder / path
        try:
            if _is_link(target) or _file_hash(target) != written:
                complete = False
            elif path in state.replaced:
                target.write_bytes(state.replaced[path])
            else:
                target.unlink()
        except OSError:
            complete = False
    state.created.clear()
    state.replaced.clear()
    state.written.clear()
    if complete:
        # Nothing of this export is left, so the record is the earlier one again.
        earlier = {
            state.names.get(key, key): sorted(values) for key, values in state.known.items()
        }
        with contextlib.suppress(OSError, ContextError):
            _record(folder, earlier)


def _finish_folder(folder: Path, files: dict[str, str], state: _FolderWrite) -> None:
    """After the index is in place: remove files only the earlier export wrote, and record.

    They stay until now, so an index that could not be replaced still finds its files.
    A file that was changed since export wrote it is left where it is.
    """
    current = [folder / path for path in files]
    for key in state.known:
        path = state.names.get(key, key)
        stale = folder / path
        if path in files or not (GENERATED_FILE.fullmatch(path) and stale.is_file()):
            continue
        # Where names differ only in case, the folder decides whether they are one file.
        if any(_same_file(stale, other) for other in current):
            continue
        if _as_written(folder, path, state.known):
            stale.unlink()
    _record(
        folder,
        {path: [hashlib.sha256(text.encode("utf-8")).hexdigest()] for path, text in files.items()},
    )


def _described(working: Path) -> tuple[dict[str, str], dict[str, int]]:
    """AI summary and number of source images of each described sheet, by sheet id."""
    summaries: dict[str, str] = {}
    images: dict[str, int] = {}
    for evidence in sorted((working / "img").glob("*/sheet-*/*/evidence.json")):
        key = evidence.parent.parent.name.removeprefix("sheet-")
        try:
            images[key] = len(json.loads(evidence.read_text(encoding="utf-8")).get("images") or [])
            output = json.loads(evidence.with_name("output.json").read_text(encoding="utf-8"))
            summary = output["data"]["summary"]
        except (OSError, ValueError, KeyError, TypeError, AttributeError):
            continue
        if isinstance(summary, str):
            summaries[key] = summary
    return summaries, images


def _plain_markdown(text: str) -> str:
    # Export files have provenance, but are not managed synchronization notes.
    return re.sub(r"(?m)^<!-- excel-catalog:(?:begin|end) [^\n]+ -->\n?", "", text)


def _generate(
    config: AppConfig,
    book: Path,
    target: Path,
    source: SourceConfig,
    preview: str,
    working: Path,
    sheet_names: list[str],
    logger: logging.Logger,
    *,
    dry_run: bool,
    cache: DescriptionCache | None = None,
) -> dict[str, Any]:
    staged = working / STAGED_NOTE
    if not dry_run:
        staged.write_text(preview, encoding="utf-8", newline="\n")
    result = run_context(
        source,
        config.context,
        workbook_selector=str(book),
        sheet_names=sheet_names,
        all_sheets=not sheet_names,
        list_only=False,
        dry_run=dry_run,
        force=False,
        logger=logger,
        note_path=staged,
        preview_text=preview,
        include_overview=True,
        storage_root=working / "runtime",
        usage_root=state_root() / "export" / "usage",
        log_label="AI export",
        cache=cache,
    )
    result["command"] = "export"
    for item in result["results"]:
        item["notePath"] = str(target)
    return result


def _failure(result: dict[str, Any], cache: DescriptionCache | None) -> ContextError:
    """The error that stopped generation, saying what the next run will not redo."""
    message = next(item["message"] for item in result["results"] if item["status"] == "error")
    done = sum("sheet" in item and item.get("saved") is True for item in result["results"])
    if cache is not None and done:
        # With --regenerate, the same command would describe the saved sheets again.
        again = "the same command" if cache.read else "the command without --regenerate"
        message += f" {done} sheet description(s) are saved; run {again} to continue."
    return ContextError(message)


def _copy_assets(source: Path, destination: Path) -> None:
    """Copy one generation's files beside the note.

    A reused description keeps its folder name, so the folder may be there from an
    earlier export: files already there are kept when they are the same.
    """
    if _is_link(destination):
        raise ContextError("Export assets directory must not be a symbolic link or junction")
    destination.mkdir(parents=True, exist_ok=True)
    for path in sorted(source.iterdir()):
        target = destination / path.name
        data = path.read_bytes()
        if not os.path.lexists(target):
            # Another export may publish the same file now: a complete file is put in
            # place without replacing one, and the one found there is compared below.
            temporary = _write_working(destination, data)
            try:
                _create(temporary, target, data)
                continue
            except FileExistsError:
                pass
            finally:
                temporary.unlink(missing_ok=True)
        if _is_link(target) or not target.is_file() or target.read_bytes() != data:
            raise ContextError(
                f"Export assets differ from the saved description: {target}. "
                "Remove that folder, or use --regenerate to describe the sheet again."
            )


def _publish(
    book: Path,
    data: bytes,
    target: Path,
    previous: bytes | None,
    text: str,
    working: Path | None,
    root: Path | None = None,
    *,
    folder: Path | None = None,
    files: dict[str, str] | None = None,
    force: bool = False,
) -> None:
    """Write the note; a split note also gets `files` and its images in `folder`."""
    if read_shared(book) != data:
        raise ContextError("Workbook changed during export; run export again")
    _unchanged_output(target, previous)
    # Folders may be relinked during generation; check the boundary again before writing.
    if not _within(target.parent, root):
        raise ContextError("Export output escapes --output-dir through a link")
    target.parent.mkdir(parents=True, exist_ok=True)
    if not _within(target.parent, root):
        raise ContextError("Export output escapes --output-dir through a link")
    lock = _lock_file(target)
    try:
        stream = lock.open("x", encoding="utf-8", errors="surrogateescape")
    except FileExistsError:
        try:
            owner = lock.read_text(encoding="utf-8", errors="surrogateescape").strip()
        except (OSError, UnicodeError):
            owner = ""
        if _lock_key(owner) == _lock_key(target.name):
            raise ContextError(
                f"Another export may be writing {target.name}. If none is, remove the lock "
                f"it left: {lock}"
            ) from None
        # Not known as this note's lock, so removing it is not suggested.
        raise ContextError(
            f"{target.name} was not written: {lock} is in the way. It may be the lock of an "
            "export that has just started or of another note, or a file of another tool."
        ) from None
    try:
        with stream:
            # The lock's name is short, so it says here which note it belongs to.
            stream.write(target.name + "\n")
            stream.flush()
            _unchanged_output(target, previous)
            home = target.parent
            state: _FolderWrite | None = None
            try:
                if folder is not None:
                    # The files and their record come first: a failure after this leaves
                    # a folder that the next export still recognizes as its own.
                    state = _write_folder(folder, files or {}, root, force)
                    home = folder
                if working is not None:
                    assets = home / "img"
                    if _is_link(assets):
                        raise ContextError(
                            "Export assets directory must not be a symbolic link or junction"
                        )
                    for generation in sorted((working / "img").glob("*/*/*")):
                        if generation.is_dir():
                            destination = home / generation.relative_to(working)
                            if not is_inside(destination, assets):
                                raise ContextError("Export assets escape their output directory")
                            _copy_assets(generation, destination)
                temporary = _write_working(target.parent, _plain_markdown(text).encode("utf-8"))
                try:
                    if read_shared(book) != data:
                        raise ContextError("Workbook changed before export publication")
                    _unchanged_output(target, previous)
                    temporary.replace(target)
                finally:
                    temporary.unlink(missing_ok=True)
            except BaseException:
                # The index was not replaced, so its folder goes back to what it describes.
                if folder is not None and state is not None:
                    _restore_folder(folder, state)
                raise
            if folder is not None and state is not None:
                _finish_folder(folder, files or {}, state)
    finally:
        lock.unlink(missing_ok=True)


def _finish(
    book: Path,
    data: bytes,
    target: Path,
    previous: bytes | None,
    text: str,
    working: Path | None,
    root: Path | None,
    folder: Path | None,
    rendered: _Rendered,
    force: bool,
) -> None:
    """Publish the note as one file, or as an index with the files of its folder."""
    files = None
    if folder is not None and rendered.plan is not None:
        summaries, images = _described(working) if working is not None else ({}, {})
        text, files = split_note(
            text,
            book=book.name,
            index_name=target.name,
            folder=folder.name,
            sheets=rendered.sheets,
            texts=rendered.texts,
            plan=rendered.plan,
            summaries=summaries,
            images=images,
            all_colors=rendered.all_colors,
        )
    _publish(
        book, data, target, previous, text, working, root, folder=folder, files=files, force=force
    )


def _length_hint(error: Exception) -> str:
    """What to try when a path the system refused is long enough to be the reason."""
    name = getattr(error, "filename", None)
    if (
        os.name != "nt"
        or not isinstance(error, OSError)
        or not isinstance(name, str)
        or len(name) <= WINDOWS_FOLDER_PATH
    ):
        return ""
    return (
        f" The path has {len(name)} characters, which may be too long for Windows: pass "
        "a shorter path, or enable long paths in Windows (LongPathsEnabled)."
    )


def _kept_purpose(body: str) -> str:
    # In every full layout the first level-two section after the map is the workbook summary.
    body = body.replace("\r\n", "\n")
    after_map = re.split(r"(?m)^## Workbook Map[ \t]*\r?$", body, maxsplit=1)[-1]
    heading = re.search(r"(?m)^## (?!Workbook Map).+\r?\n", after_map)
    if not heading:
        return ""
    paragraph = after_map[heading.end() :].strip().split("\n\n", 1)[0]
    if paragraph.startswith(("#", "|", "<!--")):
        return ""
    return re.split(r"(?<=[。！？])|(?<=[.!?])\s", " ".join(paragraph.split()), maxsplit=1)[0][:120]


def _fenced(lines: list[str]) -> set[int]:
    """Indexes of the lines that fenced code blocks hold, their fences included.

    A block ends at a fence of the same character that is at least as long as the one
    that opened it; one that is never closed runs to the end.
    """
    inside: set[int] = set()
    opened: tuple[str, int] | None = None
    for index, line in enumerate(lines):
        fence = re.match(r" {0,3}(`{3,}|~{3,})(.*)", line.rstrip("\r\n"))
        if opened is None:
            # Text after an opening fence of backticks holds no backtick.
            if fence and not (fence.group(1)[0] == "`" and "`" in fence.group(2)):
                opened = (fence.group(1)[0], len(fence.group(1)))
                inside.add(index)
            continue
        inside.add(index)
        if (
            fence
            and fence.group(1)[0] == opened[0]
            and len(fence.group(1)) >= opened[1]
            and not fence.group(2).strip()
        ):
            opened = None
    return inside


def _index_text(previous: bytes | None, target: Path, rows: list[list[str]]) -> bytes:
    """The index with its table renewed; whatever else an earlier index holds is kept.

    Its reader may have added notes or Frontmatter entries to choose workbooks by.
    """
    table = [
        INDEX_BEGIN,
        "| Workbook | Sheets | Purpose | Last modified by | Modified | Status |",
        "| --- | ---: | --- | --- | --- | --- |",
        *("| " + " | ".join(table_cell(cell) for cell in row) + " |" for row in rows),
        INDEX_END,
    ]
    fields = {"generatedAt": utc_now(), "workbooks": len(rows)}
    if previous is None:
        front = {"type": "ExcelExportIndex", "schemaVersion": "1.0", **fields}
        header = yaml.dump(front, Dumper=ExportDumper, allow_unicode=True, sort_keys=False)
        lines = ["---", header.rstrip(), "---", "", "# Excel workbooks overview", "", *table]
        return ("\n".join(lines) + "\n").encode()
    marked = previous.startswith(b"\xef\xbb\xbf")
    text = previous.decode("utf-8-sig")
    earlier = parse_note(target, text).frontmatter
    if earlier.get("type") != "ExcelExportIndex":
        raise ContextError("Existing file is not an ExcelExportIndex; it was not replaced")
    opening = FRONTMATTER.match(text)
    body = opening.end() if opening else 0
    # Each marker is one whole line of the body, and no code block holds them: text
    # that only mentions a marker is the reader's own.
    lines = text[body:].splitlines(keepends=True)
    code = _fenced(lines)
    places = [
        [
            index
            for index, line in enumerate(lines)
            if line.strip("\r\n") == marker and index not in code
        ]
        for marker in (INDEX_BEGIN, INDEX_END)
    ]
    if (
        any(len(found) != 1 for found in places)
        or text.count(INDEX_BEGIN) != 1
        or text.count(INDEX_END) != 1
        or places[1][0] < places[0][0]
    ):
        raise ContextError(
            "Existing index has no table between its excel-catalog markers; it was not replaced"
        )
    newline = "\r\n" if "\r\n" in text else "\n"
    ending = lines[places[1][0]][len(INDEX_END) :]
    lines[places[0][0] : places[1][0] + 1] = [newline.join(table) + ending]
    text = text[:body] + "".join(lines)
    try:
        text = patch_frontmatter(text, fields)
        renewed = parse_note(target, text).frontmatter
    except (ValueError, NoteError) as exc:
        raise ContextError(f"Cannot update the existing index's Frontmatter: {exc}") from exc
    if {**earlier, **fields} != renewed:
        raise ContextError(
            "Updating the existing index would change its other Frontmatter entries; "
            "it was not replaced"
        )
    return (b"\xef\xbb\xbf" if marked else b"") + text.encode("utf-8")


def _write_index(target: Path, rows: list[list[str]], root: Path, dry_run: bool) -> str:
    _check_lengths(target, None, [], None)
    previous = _guard_output(target, True, root)
    data = _index_text(previous, target, rows)
    if dry_run:
        return "would-write"
    target.parent.mkdir(parents=True, exist_ok=True)
    if not _within(target.parent, root):
        raise ContextError("Index output folder changed during export")
    lock = _lock_file(target)
    stream = lock.open("x", encoding="utf-8")
    try:
        with stream:
            stream.write(target.name + "\n")
        temporary = _write_working(target.parent, data)
        try:
            _unchanged_output(target, previous)
            if previous is None:
                _create(temporary, target, data)
            else:
                temporary.replace(target)
        finally:
            temporary.unlink(missing_ok=True)
    finally:
        lock.unlink(missing_ok=True)
    return "written"


def run_export(
    config: AppConfig,
    input_path: Path,
    *,
    output: Path | None,
    with_context: bool,
    sheet_names: list[str],
    dry_run: bool,
    force: bool,
    logger: logging.Logger,
    output_dir: Path | None = None,
    marks: bool = True,
    all_colors: bool = False,
    layout: str = "single",
    use_cache: bool = True,
    regenerate: bool = False,
    cache_dir: Path | None = None,
    mode: str | None = None,
    generator: str | None = None,
    prompt_profile: str | None = None,
    reference_texts: tuple[str, ...] = (),
    reference_files: tuple[Path, ...] = (),
    no_reference: bool = False,
) -> dict[str, Any]:
    if layout not in {"single", "split"}:
        raise ConfigError(f"Unknown export layout: {layout!r}")
    mode = mode or ("full" if with_context else "text")
    if mode not in {"text", "overview", "full"} or (with_context and mode != "full"):
        raise ConfigError("Invalid export mode or incompatible --context")
    if sheet_names and mode != "full":
        raise ConfigError("--sheet requires --mode full or --context")
    with_context = mode == "full"
    split = layout == "split"
    cache: DescriptionCache | None = None
    if mode != "text" and use_cache:
        try:
            location = cache_dir.expanduser().absolute() if cache_dir is not None else default_root()
            cache = DescriptionCache(location, logger, read=not regenerate)
        except OSError as exc:
            # The export itself does not depend on descriptions saved earlier.
            logger.warning("Saved descriptions are not available: %s", exc)
        if cache is not None and not dry_run:
            removed = cache.prune(briefs_only=True) if mode == "overview" else cache.prune()
            if removed:
                logger.info(
                    "Removed %d saved description(s) not used for %d days.", removed, KEEP_DAYS
                )
    if mode != "text":
        config = replace(
            config,
            context=resolve_generation(
                config,
                generator=generator,
                prompt_profile=prompt_profile,
                reference_texts=reference_texts,
                reference_files=reference_files,
                no_reference=no_reference,
            ),
        )
    # Resolved once: a folder relinked later cannot send the notes and their index apart.
    input_path = input_path.expanduser().resolve()
    pairs = _targets(input_path, output, output_dir)
    # Fix the real output root once, so later relinking cannot move the boundary.
    root = real_path(output_dir.expanduser().absolute()) if output_dir is not None else None
    writing = load_context_profile(config.context, stage="overview") if mode == "overview" else None
    index = None
    if writing and input_path.is_dir():
        index_dir = output_dir.expanduser().absolute() if output_dir else input_path
        index = index_dir / "excel-overview.md"
    # The same boundary as the notes: relinking --output-dir later does not move it.
    index_root = (root or real_path(index.parent)) if index else None
    rows: list[list[str]] = []
    actions: list[Action] = []
    for book, target in pairs:
        action = Action(
            status="export-error", source_root_id="", source_path=str(book), note_path=str(target)
        )
        actions.append(action)
        folder = _split_folder(target) if split else None
        if folder is not None:
            action.details["folderPath"] = str(folder)
        started = time.monotonic()
        stats = overview_stats()
        if writing:
            action.details["overview"] = stats
        sheet_count = purpose = modified_by = modified = ""
        try:
            # A split note keeps its images in its folder, not beside the note.
            previous = _guard_output(target, force, root, assets=with_context and not split)
            if writing and previous:
                existing = _existing_export_target(target, previous)
                fm = existing.frontmatter
                if fm.get("type") == "ExcelExport" and fm.get("generationMethod") == "context":
                    recorded = plain_path(Path(str(fm.get("sourceFullPath", ""))))
                    if os.path.normcase(str(recorded)) != os.path.normcase(str(plain_path(book))):
                        raise ContextError(
                            "Export output holds the sheet descriptions of another workbook "
                            "(its sourceFullPath differs); --mode overview does not replace "
                            "it. Export this workbook with --mode full, or move that note."
                        )
                    purpose = str(fm.get("overviewPurpose") or _kept_purpose(existing.body))
                    action.status = stats["status"] = "kept"
                    continue
            data = read_shared(book)
            source = SourceConfig(
                "export", book.parent, ("*.xlsx", "*.xlsm"), target.parent, single_workbook=book
            )
            info = inspect_workbook(book, source, max_text_chars=1)
            if info.read_status != "ok":
                raise ContextError("Cannot read workbook: " + " | ".join(info.warnings))
            if read_shared(book) != data:
                raise ContextError("Workbook changed while preparing export")
            sheet_count = str(len(info.sheets))
            modified_by, modified = (
                info.core.get("lastModifiedBy", ""),
                info.core.get("modified", ""),
            )
            rendered = _render_note(
                info,
                data,
                with_context,
                marks=marks,
                all_colors=all_colors,
                split=split,
                overview=writing is not None,
                sheet_names=sheet_names,
            )
            preview = rendered.text
            planned: list[str] = []
            if folder is not None and rendered.plan is not None:
                planned = [*rendered.plan.sheets.values(), *rendered.plan.files, "changes.md"]
                _guard_folder(folder, force, root, planned)
            _check_lengths(
                target,
                folder,
                planned,
                # Images are written only for the sheets that get a description.
                [
                    sheet["id"]
                    for sheet in rendered.sheets
                    if sheet["name"] in sheet_names
                    or (not sheet_names and sheet["state"] == "visible")
                ]
                if with_context
                else None,
            )
            if writing:
                section, fields = generate_overview(
                    config.context,
                    writing,
                    info,
                    data,
                    rendered.content_sheets,
                    rendered.overview_texts,
                    rendered.source_text,
                    cache,
                    dry_run,
                    stats,
                    logger,
                )
                if fields:
                    purpose = fields["overviewPurpose"]
                    marker = "<!-- excel-catalog:begin workbook-map -->"
                    preview = patch_frontmatter(preview.replace(
                        "\n" + marker, "\n" + section + "\n\n" + marker, 1
                    ), fields)
            if dry_run:
                if with_context:
                    virtual = target.parent / (".export-preview-" + uuid.uuid4().hex)
                    result = _generate(
                        config,
                        book,
                        target,
                        source,
                        preview,
                        virtual,
                        sheet_names,
                        logger,
                        dry_run=True,
                        cache=cache,
                    )
                    action.details["context"] = result
                    if result["status"] == "error":
                        raise _failure(result, None)
                action.status = "would-export"
            elif with_context:
                with tempfile.TemporaryDirectory(prefix="excel-note-export-") as directory:
                    working = Path(directory)
                    result = _generate(
                        config,
                        book,
                        target,
                        source,
                        preview,
                        working,
                        sheet_names,
                        logger,
                        dry_run=False,
                        cache=cache,
                    )
                    action.details["context"] = result
                    if result["status"] == "error":
                        raise _failure(result, cache)
                    _finish(
                        book,
                        data,
                        target,
                        previous,
                        (working / STAGED_NOTE).read_text(encoding="utf-8"),
                        working,
                        root,
                        folder,
                        rendered,
                        force,
                    )
                action.status = "exported"
            else:
                _finish(book, data, target, previous, preview, None, root, folder, rendered, force)
                action.status = "exported"
            logger.info("[%s] %s -> %s", action.status, book, target)
        except Exception as exc:
            action.message = str(exc) + _length_hint(exc)
            logger.error("Export failed for %s: %s", book, action.message)
        finally:
            if writing:
                stats["durationSeconds"] = round(time.monotonic() - started, 3)
                if action.message:
                    stats["status"] = "error"
            if index:
                if not sheet_count:
                    # A kept or refused destination can skip extraction. The index still
                    # describes the current workbook whenever its metadata is readable.
                    # Whatever stops this reading (an encrypted entry raises RuntimeError)
                    # only leaves the row's cells empty; the other workbooks go on.
                    with contextlib.suppress(Exception), zipfile.ZipFile(book) as archive:
                        props = read_core_properties(archive)
                        sheet_count = str(len(read_sheets(archive)))
                        modified_by = props.get("lastModifiedBy", "")
                        modified = props.get("modified", "")
                try:
                    relative = os.path.relpath(target, index.parent).replace(os.sep, "/")
                except ValueError:  # on another drive: no relative link leads there
                    relative = ""
                rows.append(
                    [
                        # A refused output may be another workbook's note, or outside
                        # the output folder: only a note of this workbook is linked.
                        # A backtick in the name would start code that swallows the link.
                        link(book.name.replace("`", "\\`"), relative.replace("`", "%60"))
                        if relative and action.status in {"exported", "kept", "would-export"}
                        else literal(book.name),
                        sheet_count,
                        purpose,
                        literal(modified_by),
                        literal(modified),
                        action.status,
                    ]
                )
    errors = sum(action.status == "export-error" for action in actions)
    index_fields = {}
    if index and index_root:
        try:
            index_status = _write_index(index, rows, index_root, dry_run)
        except (OSError, UnicodeError, ContextError, NoteError) as exc:
            logger.error("Cannot write workbook overview index %s: %s", index, exc)
            index_status = "error"
            errors += 1
        index_fields = {"indexPath": str(index), "indexStatus": index_status}
    if writing:
        details = [action.details["overview"] for action in actions]
        logger.info(
            "AI overview: result=%s | reused=%d | generated=%d | duration=%.3fs | AI calls=%d",
            "error" if errors else "success",
            sum(item["status"] == "cached" for item in details),
            sum(item["status"] == "written" for item in details),
            sum(item["durationSeconds"] for item in details),
            sum(item["aiCalls"] for item in details),
        )
    # Only an overview export keeps notes and writes an index; the other modes report
    # what they always did.
    kept = {"kept": sum(action.status == "kept" for action in actions)} if writing else {}
    return {
        "command": "export",
        "status": "error" if errors else "success",
        "dryRun": dry_run,
        "files": len(actions),
        "exported": sum(action.status == "exported" for action in actions),
        "planned": sum(action.status == "would-export" for action in actions),
        **kept,
        "errors": errors,
        **index_fields,
        "usage": usage_totals(actions, stage="overview" if writing else "context"),
        "results": [
            {
                "inputPath": action.source_path,
                "outputPath": action.note_path,
                "status": action.status,
                "message": action.message,
                **action.details,
            }
            for action in actions
        ],
    }
