import re
import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills" / "use-excel-notes" / "SKILL.md"


def _version(text: str) -> tuple[int, ...]:
    return tuple(int(part) for part in text.split("."))


def test_skill_declares_a_cli_version_range_that_holds_this_cli() -> None:
    # The Skill names the CLI versions it was written for as a flat string in its Frontmatter
    # metadata: ">=X.Y.Z" and an optional ",<X.Y.Z". A version bump has to update the range.
    text = SKILL.read_text(encoding="utf-8")
    front = text.split("\n---\n", 1)[0]
    match = re.search(r'^metadata:\n  requires-cli-tkn-excel-note: "([^"\n]*)"$', front, re.MULTILINE)
    assert match, "SKILL.md declares no requires-cli-tkn-excel-note in metadata"
    spec = re.fullmatch(r">=(\d+\.\d+\.\d+),<(\d+\.\d+\.\d+)", match.group(1))
    assert spec, match.group(1)
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    version = _version(project["project"]["version"])
    assert _version(spec.group(1)) <= version < _version(spec.group(2))
