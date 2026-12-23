"""The README is what a reader who does not read code relies on, so check it against the CLI."""

import os
import re
import shlex
from pathlib import Path
from typing import Any
from urllib.parse import unquote

import pytest
import yaml

from excel_catalog_pipeline import __version__
from excel_catalog_pipeline.cli import build_parser
from excel_catalog_pipeline.config import DEFAULT_CONFIG, config_as_dict, validate_config

ROOT = Path(__file__).resolve().parents[1]
README = ROOT / "README.md"
DOCS = [
    README,
    *(path for name in ("guides", "reference") for path in sorted((ROOT / "docs" / name).glob("*.md"))),
]
FENCE = re.compile(r"^( *)(`{3,})([^\n`]*)\n(.*?)^\1\2 *$", re.MULTILINE | re.DOTALL)


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _name(path: Path) -> str:
    return path.relative_to(ROOT).as_posix()


def _commands(path: Path) -> list[str]:
    blocks = [match[4] for match in FENCE.finditer(_read(path))]
    lines = [line.strip() for block in blocks for line in block.splitlines()]
    lines += re.findall(r"`([^`\n]+)`", FENCE.sub("", _read(path)))
    return [line for line in lines if re.match(r"tkn-excel-note [a-z-]", line)]


def _anchors(text: str) -> set[str]:
    """The heading anchors that GitHub generates."""
    anchors: set[str] = set()
    for heading in re.findall(r"^#{1,6} (.+)$", FENCE.sub("", text), re.MULTILINE):
        slug = re.sub(r"[^\w\- ]", "", heading.strip().lower()).replace(" ", "-")
        unique, count = slug, 0
        while unique in anchors:
            count += 1
            unique = f"{slug}-{count}"
        anchors.add(unique)
    return anchors


@pytest.mark.parametrize("path", DOCS, ids=_name)
def test_command_examples_are_accepted_by_the_cli(path: Path) -> None:
    commands = _commands(path)
    assert commands or path != README
    for command in commands:
        try:
            build_parser().parse_args(shlex.split(command)[1:])
        except SystemExit as error:  # --version and --help also exit, with 0
            assert error.code == 0, command


def test_readme_settings_match_the_defaults(tmp_path: Path) -> None:
    section = _read(README).split("### 2.3. ", 1)[1].split("\n### ", 1)[0]
    rows = re.findall(r"^\| [^|]+ \| `([\w.<>]+)` \| ([^|]+) \|", section, re.MULTILINE)
    assert len(rows) >= 10
    # What the CLI uses when only the required settings are written.
    source = {"workbooks": {"dir": str(tmp_path)}, "notes": {"dir": str(tmp_path)}}
    generation = {**DEFAULT_CONFIG["generation"], "generators": {"example": {}}}
    config = {**DEFAULT_CONFIG, "sources": {"example": source}, "generation": generation}
    resolved = config_as_dict(validate_config(config))
    for key, written in rows:
        value: Any = resolved
        for part in key.replace("<id>", "example").split("."):
            value = value[part]
        if written == "なし（必須）":
            assert value == str(tmp_path), key
        elif written == "なし":
            assert value is None or value == "", key
        else:
            expected = yaml.safe_load(written.strip("`"))
            assert (type(value), value) == (type(expected), expected), key


def test_readme_shows_the_current_version() -> None:
    assert f"`tkn-excel-note {__version__}`" in _read(README)


@pytest.mark.parametrize("path", DOCS, ids=_name)
def test_relative_links_reach_a_file_and_a_heading(path: Path) -> None:
    text = re.sub(r"`[^`\n]*`", "", FENCE.sub("", _read(path)))  # code can show link syntax
    for link in re.findall(r"\]\(([^)\s]+)\)", text):
        if re.match(r"[a-z]+:", link):
            continue
        target, _, anchor = link.partition("#")
        file = (path.parent / unquote(target)).resolve() if target else path
        assert file.exists(), link
        # Windows ignores case, GitHub does not: resolve() gives the names on disk.
        assert not target or os.path.normpath(path.parent / unquote(target)) == str(file), link
        if anchor:
            assert unquote(anchor) in _anchors(_read(file)), link
