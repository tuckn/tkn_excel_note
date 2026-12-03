"""A single structured AI overview shared by single-file and split exports."""

from __future__ import annotations

import hashlib
import html
import logging
import re
import tempfile
import time
import uuid
from contextlib import ExitStack
from pathlib import Path
from typing import Any

from .adapters.sheet_text import SheetText
from .context import _generator_identity, _key, _prepare_markdown, generation_usage
from .context_profiles import ContextProfile, _prose, fill_template, validate_output
from .context_provider import generate_markdown, resolve_profile, utc_now
from .context_source import ContextError, InputLimitError
from .description_cache import DescriptionCache
from .generation import reference_provenance
from .models import ContextConfig, WorkbookInfo
from .overview_input import build_input, image_candidates, normalized
from .overview_render import CROP_HEIGHT_POINTS, CROP_WIDTH_POINTS, MAX_EDGE, render_overviews
from .paths import state_root

MAX_RELATED_DOCUMENTS = 10
MAX_VERSION_CLUES = 5
MAX_UNCERTAINTIES = 3


def overview_stats() -> dict[str, Any]:
    return dict(
        status="error",
        aiCalls=0,
        images=0,
        textOnly=True,
        truncatedSheets=[],
        droppedDocuments=0,
        inputChars=0,
        durationSeconds=0.0,
        renderSeconds=0.0,
        aiSeconds=0.0,
    )


MARKDOWN_SIGNS = re.compile(r"([\\`*_\[\]~=#$%])")


def literal(text: str) -> str:
    """Text from a workbook on one line, with nothing a Markdown viewer would act on."""
    return MARKDOWN_SIGNS.sub(r"\\\1", html.escape(" ".join(text.split()), quote=False))


def _named(name: str, corpus: str) -> bool:
    """Whether the text names the document itself, not a longer name that contains it.

    `design.pdf` is not named by a text that only holds `pre-design.pdf` or
    `design.pdf.bak` (a period that ends a sentence is fine). Japanese has no word boundaries, so text before a name that
    starts with kana or kanji is not checked.
    """
    before = r"(?<![a-z0-9_.\-])" if re.match(r"[a-z0-9]", name) else ""
    after = r"(?![a-z0-9_\-]|\.\w)" if re.search(r"[a-z0-9]\Z", name) else ""
    return re.search(before + re.escape(name) + after, corpus) is not None


def table_cell(text: str) -> str:
    return " ".join(text.splitlines()).replace("|", "&#124;")


def format_overview(
    profile: ContextProfile, answer: dict[str, Any], info: WorkbookInfo, corpus: str
) -> tuple[str, str, int]:
    validate_output(profile, answer)
    labels = profile.labels

    def prose(text: str) -> str:
        return _prepare_markdown(_prose(text), set())[0]

    def citation(text: str, where: str) -> str:
        return (
            "- "
            + " ".join(prose(text).splitlines())
            + labels["location"].replace("{}", " ".join(prose(where).splitlines()))
        )

    roles = {s["name"]: s["role"] for s in answer["sheets"]}
    sheets = [f"| {labels['sheet']} | {labels['role']} |", "| --- | --- |"]
    for sheet in info.sheets:
        name = sheet["name"]
        role = prose(roles[name]) if name in roles else labels["missing"]
        hidden = labels["hidden"] if sheet.get("state", "visible") != "visible" else ""
        sheets.append(
            f"| {table_cell(literal(name))}{hidden} | {table_cell(role)} |"
        )
    related: list[str] = []
    seen = set()
    dropped = 0
    for document in answer["related_documents"]:
        name = normalized(document["name"])
        if not name or name == normalized(info.path.name) or not _named(name, corpus):
            dropped += 1
        elif name not in seen and len(related) < MAX_RELATED_DOCUMENTS:
            related.append(citation(document["name"], document["where"]))
            seen.add(name)
    clues = [
        f"- {labels[label]}: " + literal(info.core[key])
        for label, key in (("modified_by", "lastModifiedBy"), ("modified", "modified"))
        if info.core.get(key)
    ]
    clues.extend(
        citation(item["clue"], item["where"])
        for item in answer["version_clues"][:MAX_VERSION_CLUES]
    )
    purpose = " ".join(prose(answer["purpose"]).splitlines())
    values = {
        "purpose": purpose,
        "summary": prose(answer["summary"]),
        "sheets": "\n".join(sheets),
        "related_documents": "\n".join(related) or labels["no_documents"],
        "version_clues": "\n".join(clues),
        "uncertainties": "\n".join(
            "- " + prose(text).replace("\n", "\n  ")
            for text in answer["uncertainties"][:MAX_UNCERTAINTIES]
        ),
    }
    return f"## {labels['heading']}\n\n" + fill_template(profile, values), purpose, dropped


def generate_overview(
    config: ContextConfig,
    profile: ContextProfile,
    info: WorkbookInfo,
    data: bytes,
    sheets: list[dict[str, str]],
    texts: dict[str, SheetText],
    corpus: str,
    cache: DescriptionCache | None,
    dry_run: bool,
    stats: dict[str, Any],
    logger: logging.Logger,
) -> tuple[str, dict[str, str]]:
    candidates = image_candidates(info, sheets, config.max_images)
    connection = resolve_profile(config)
    identity = {
        "writingProfile": profile.name,
        "prompt": profile.prompt_sha256,
        "schema": profile.schema_sha256,
        "reference": reference_provenance(config)["sha256"],
        "generator": _generator_identity(connection),
    }

    def prepare(
        names: list[str], partial: dict[str, str] | None = None
    ) -> tuple[dict[str, Any], str]:
        entry = build_input(info, sheets, texts, names, config.max_input_chars, partial)
        stats.update(inputChars=entry.chars, truncatedSheets=entry.truncated)
        # The saved source identifies changes to drawings before any PNGs exist.
        rendering = (
            [
                MAX_EDGE,
                config.image_dpi,
                CROP_WIDTH_POINTS,
                CROP_HEIGHT_POINTS,
                info.content_fingerprint,
            ]
            if names
            else None
        )
        return entry.evidence, _key({**identity, "input": entry.evidence, "render": rendering})

    def usable(saved: dict[str, Any] | None) -> dict[str, Any] | None:
        if saved and "output" not in saved:
            return None
        if saved:
            try:
                format_overview(profile, saved["output"], info, corpus)
            except ContextError as exc:
                logger.warning("Ignoring unusable saved overview: %s", exc)
                return None
        return saved

    names = [name for name, _ in candidates]
    try:
        evidence, key = prepare(names)
    except InputLimitError:
        if not names:
            raise
        logger.warning("Overview image list exceeds the input limit; using text only.")
        candidates, names = [], []
        evidence, key = prepare(names)
    planned_key = key
    partial: dict[str, str] = {}
    remember_selection = False
    entry = cache.book_brief(key, preview=dry_run) if cache else None
    saved = usable(entry)
    if cache and entry and "output" not in entry and "imageSheets" in entry:
        # Excel can find a candidate blank (e.g. all its content is hidden). Its
        # smaller nonempty image set has its own input and key. Never redirect a
        # failed render to a text-only answer before trying Excel again.
        selected = entry["imageSheets"]
        if selected and selected == [name for name in names if name in selected]:
            try:
                actual_evidence, actual_key = prepare(selected, entry.get("partialImageRanges"))
            except InputLimitError:
                logger.warning("Saved overview image ranges exceed the current input limit.")
            else:
                saved = usable(cache.book_brief(actual_key, preview=dry_run))
                if saved:
                    evidence, key, names = actual_evidence, actual_key, selected
                else:
                    evidence, key = prepare(names)
    if dry_run:
        if saved:
            stats.update(images=len(names), textOnly=not names)
        stats["status"] = "would-reuse" if saved else "would-generate"
        return "", {}
    if saved is None:
        with ExitStack() as temporary:
            images: dict[str, Path] = {}
            failed = False
            if candidates:
                started = time.monotonic()
                try:
                    if len(data) > config.max_workbook_mb * 1024**2:
                        raise ContextError("Workbook exceeds generation.limits.max_workbook_mb")
                    folder = temporary.enter_context(
                        tempfile.TemporaryDirectory(
                            prefix="excel-note-overview-", ignore_cleanup_errors=True
                        )
                    )
                    rendered = render_overviews(
                        data, info.path.suffix, candidates, Path(folder), config
                    )
                    images, partial = rendered.images, rendered.partial_ranges
                    failed = bool(rendered.warnings)
                    for sheet_name, warning in rendered.warnings.items():
                        logger.warning(
                            "Overview image unavailable for sheet %s; using its text: %s",
                            sheet_name,
                            warning,
                        )
                except Exception as exc:
                    logger.warning("Overview rendering unavailable; using text only: %s", exc)
                finally:
                    stats["renderSeconds"] = round(time.monotonic() - started, 3)
            if names != list(images) or partial:
                names = list(images)
                try:
                    evidence, key = prepare(names, partial)
                except InputLimitError:
                    logger.warning("Overview image ranges exceed the input limit; using text only.")
                    names, images, partial = [], {}, {}
                    evidence, key = prepare(names)
                # A sheet that is blank or was cropped stays so; one that failed with an
                # error may be drawn next time, so that choice is not remembered.
                remember_selection = bool(names) and key != planned_key and not failed
                saved = usable(cache.book_brief(key)) if cache else None
            if saved is None:
                outputs: list[dict[str, Any]] = []
                records: list[dict[str, Any]] = []
                started = time.monotonic()
                stats.update(images=len(images), textOnly=not images)
                try:
                    generate_markdown(
                        config,
                        evidence,
                        list(images.values()),
                        state_root() / "export" / "usage" / f"{uuid.uuid4().hex}.json",
                        logger,
                        profile=connection,
                        stage="overview",
                        writing_profile=profile,
                        on_output=outputs.append,
                        on_usage=records.append,
                        format_output=lambda answer: format_overview(profile, answer, info, corpus)[
                            0
                        ],
                    )
                finally:
                    stats.update(
                        aiSeconds=round(time.monotonic() - started, 3),
                        aiCalls=len(records),
                        usage=generation_usage(records),
                    )
                saved = {
                    "output": outputs[0],
                    "generatedAt": utc_now(),
                    "snapshotSha256": hashlib.sha256(data).hexdigest(),
                    "provider": connection.provider,
                    "model": connection.model,
                }
                stats["status"] = "written"
    section, purpose, dropped = format_overview(profile, saved["output"], info, corpus)
    if stats["status"] != "written":
        stats["status"] = "cached"
    elif cache:
        stored = cache.save_book_brief(key, saved)
        remember_selection = remember_selection and stored
    if cache and remember_selection:
        cache.save_book_brief(planned_key, {"imageSheets": names, "partialImageRanges": partial})
    stats.update(images=len(names), textOnly=not names, droppedDocuments=dropped)
    section += (
        f"\n\n<!-- Saved-file snapshot SHA256: {saved['snapshotSha256']}; "
        f"generated: {saved['generatedAt']}; provider: {saved['provider']}; "
        f"requested model: {saved.get('model') or 'provider default'}; profile: {profile.name}; "
        f"version: {profile.version}; profile SHA256: {profile.sha256} -->"
    )
    return section, {
        "generationMethod": "overview",
        "overviewPurpose": purpose,
        "overviewGeneratedAt": saved["generatedAt"],
        "overviewProfile": profile.name,
    }
