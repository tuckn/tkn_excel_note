from __future__ import annotations

import json

import pytest
import yaml

from excel_catalog_pipeline import note_migration
from excel_catalog_pipeline.note_frontmatter import (
    FENCE,
    HEAD,
    TAIL,
    NoteFrontmatterError,
    NoteLoader,
    normalize_frontmatter,
    normalize_note,
    normalize_timestamp,
    same_note,
)
from excel_catalog_pipeline.note_layout import patch_frontmatter

LEGACY = """---
type: Excel
schemaVersion: "2.1"
title: Example
description:
cover: '[[img/cover.png]]'
keywords: ['[[Equipment]]']
sourceFullPath: 'C:\\path\\to\\book.xlsx'
sourceCreated: 2026-06-20T20:44:56Z
date: 2026-06-21T05:44:56+09:00
updated: 2026-10-04T04:31:15.986320+00:00
noteId: fixed-id
custom: [keep, these]
contextStatus: not-generated
---
# Manual H1

Untouched user text.
"""


def values(text):
    return yaml.load(FENCE.match(text)["yaml"], Loader=NoteLoader)


@pytest.mark.parametrize("newline", ["\n", "\r\n"])
@pytest.mark.parametrize("bom", ["", "\ufeff"])
def test_normalization_preserves_body_identity_custom_values_and_is_stable(newline, bom):
    text = bom + LEGACY.replace("\n", newline)
    before = values(text)
    result = normalize_note(text)
    after = values(result)
    assert result.startswith(bom + "---" + newline)
    assert result[FENCE.match(result).end() :] == newline + text[FENCE.match(text).end() :]
    assert after["noteId"] == before["noteId"]
    assert after["custom"] == before["custom"]
    assert after["sourceFullPath"] == before["sourceFullPath"]
    assert after["keywords"] == before["keywords"]
    assert after["created"] == before["date"] and "date" not in after
    assert after["updated"] == "2026-10-04T13:31:15+09:00"
    assert after["sourceCreated"] == "2026-06-21T05:44:56+09:00"
    assert after["description"] == "" and after["tags"] == []
    assert tuple(after)[:6] == HEAD and tuple(after)[-3:] == TAIL
    assert after["schemaVersion"] == "4.0.0" and after["type"] == "Excel"
    assert f"---{newline}type: Excel{newline}" in result
    assert 'updated: "2026-10-04T13:31:15+09:00"' in result
    assert '- "[[Equipment]]"' in result
    assert normalize_note(result) == result


@pytest.mark.parametrize("old_type", ["excel", '"excel"', "Excel", '"Excel"'])
def test_older_type_spellings_are_written_as_plain_proper_noun(old_type):
    text = LEGACY.replace("type: Excel", f"type: {old_type}").replace('"2.1"', '"3.0.0"')
    result = normalize_note(text)
    assert values(result)["type"] == "Excel" and values(result)["schemaVersion"] == "4.0.0"
    assert result.startswith('---\ntype: Excel\nschemaVersion: "4.0.0"\n')
    assert normalize_note(result) == result


@pytest.mark.parametrize(
    "timestamp, expected",
    [
        ("2026-06-20T20:44:56.123Z", "2026-06-21T05:44:56+09:00"),
        ("2026-06-20T16:44:56-04:00", "2026-06-21T05:44:56+09:00"),
        ("2026-06-21", "2026-06-21"),
        (None, ""),
        ("", ""),
    ],
)
def test_timestamp_contract(timestamp, expected):
    assert normalize_timestamp(timestamp, "updated") == expected


@pytest.mark.parametrize("timestamp", ["2026-06-21T05:44:56", "invalid", "2026-02-30", 42])
def test_invalid_or_timezone_less_dates_are_not_guessed(timestamp):
    with pytest.raises(NoteFrontmatterError):
        normalize_timestamp(timestamp, "updated")


def test_conflicting_creation_dates_are_rejected_even_within_one_second():
    for created in ("2026-06-21T05:44:57+09:00", "2026-06-21T05:44:56.001+09:00"):
        with pytest.raises(NoteFrontmatterError, match="disagree"):
            normalize_note(LEGACY.replace("date:", f"created: {created}\ndate:"))
    same = normalize_frontmatter(
        {"date": "2026-06-20T20:44:56Z", "created": "2026-06-21T05:44:56+09:00"}
    )
    assert same["created"] == "2026-06-21T05:44:56+09:00" and "date" not in same


def test_duplicate_keys_are_rejected():
    with pytest.raises(NoteFrontmatterError, match="unique"):
        normalize_note(LEGACY.replace("noteId: fixed-id", "noteId: fixed-id\nnoteId: different"))


def test_same_note_ignores_layout_but_not_values_or_body():
    new = normalize_note(LEGACY)
    assert "tags: []\n" in new
    moved = new.replace("tags: []\n", "").replace("created:", "tags: []\ncreated:")
    unquoted = moved.replace('title: "Example"', "title: Example").replace(
        'updated: "2026-10-04T13:31:15+09:00"', "updated: 2026-10-04T13:31:15+09:00"
    )
    assert new != moved != unquoted
    assert same_note(new, moved) and same_note(new, unquoted)
    assert not same_note(new, moved.replace("tags: []", "tags: [mine]"))
    assert not same_note(new, moved.replace("keep, these", "these, keep").replace("- keep\n- these", "- these\n- keep"))
    assert not same_note(new, moved + "One more line.\n")
    assert not same_note(new, "No Frontmatter\n")
    # Quotes that keep the type for every YAML reader are not optional.
    needed = normalize_note(
        LEGACY.replace("custom: [keep, these]", 'custom: "1e3"\ncount: 16\nterms: ["2026-10-11"]')
    )
    assert same_note(needed, needed.replace("count: 16", "count: 0x10"))
    assert not same_note(needed, needed.replace('"1e3"', "1e3"))
    assert not same_note(needed, needed.replace('"1e3"', "1e3").replace("count: 16", "count: 0x10"))
    assert '- "2026-10-11"' in needed
    assert not same_note(needed, needed.replace('- "2026-10-11"', "- 2026-10-11"))
    # A value that contains itself falls back to comparing the text, without an error.
    cyclic = LEGACY.replace("custom: [keep, these]", "custom: &loop [*loop]")
    assert same_note(cyclic, cyclic)
    assert not same_note(cyclic, cyclic.replace("*loop]", "*loop ]"))


def test_ai_patch_uses_same_order_and_preserves_body():
    original = normalize_note(LEGACY)
    result = patch_frontmatter(
        original,
        {
            "contextStatus": "current",
            "contextProfiles": ["default-en", "default-ja"],
            "contextAnalyzedSheets": ["Data"],
            "contextGeneratedAt": "2026-10-06T23:01:02.987654Z",
            "updated": "2026-10-06T23:01:02.987654Z",
        },
    )
    after = values(result)
    assert tuple(after)[-3:] == TAIL
    assert after["contextProfiles"] == ["default-en", "default-ja"]
    assert "# --- Context generation ---\ncontextStatus: current\ncontextProfiles:" in result
    assert after["contextGeneratedAt"] == "2026-10-07T08:01:02+09:00"
    assert after["created"] == values(original)["created"]
    assert result[FENCE.match(result).end() :] == original[FENCE.match(original).end() :]
    assert normalize_note(result) == result


FINGERPRINT = "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"


def test_hash_items_are_always_double_quoted():
    result = normalize_note(
        LEGACY.replace(
            "contextStatus: not-generated",
            f"contextStatus: current\ncontextSourceFingerprint: {FINGERPRINT}",
        )
    )
    assert f'contextSourceFingerprint: "{FINGERPRINT}"' in result.splitlines()
    patched = patch_frontmatter(result, {"contextSourceFingerprint": "a1b2c3d"})
    assert 'contextSourceFingerprint: "a1b2c3d"' in patched.splitlines()
    assert values(patched)["contextSourceFingerprint"] == "a1b2c3d"
    assert normalize_note(patched) == patched


@pytest.mark.parametrize(
    "value",
    ["yes", "y", "Off", "null", "1.0", "1e3", "0o17", "00123", "2026-10-11", "[x]", "a: b", " x"],
)
def test_strings_that_need_quotes_are_double_quoted_and_round_trip(value):
    quoted = json.dumps(value)
    result = normalize_note(
        LEGACY.replace(
            "custom: [keep, these]", f"custom: {quoted}\nsubject: {quoted}\ntags: [{quoted}]"
        )
    )
    lines = result.splitlines()
    assert {f"custom: {quoted}", f"subject: {quoted}", f"- {quoted}"} <= set(lines)
    for loader in (yaml.SafeLoader, NoteLoader):
        loaded = yaml.load(FENCE.match(result)["yaml"], Loader=loader)
        assert loaded["custom"] == loaded["subject"] == value and loaded["tags"] == [value]
    assert normalize_note(result) == result


def test_single_quotes_stay_only_for_backslash_values():
    result = normalize_note(
        LEGACY.replace("custom: [keep, these]", "custom: '[\\d+]'\nplain: 'Weekly review'")
    )
    lines = result.splitlines()
    assert "custom: '[\\d+]'" in lines and "plain: Weekly review" in lines
    assert "sourceFullPath: 'C:\\path\\to\\book.xlsx'" in lines
    assert values(result)["custom"] == "[\\d+]"
    assert normalize_note(result) == result


def test_migration_updates_quoting_of_earlier_notes_and_reruns_cleanly(tmp_path):
    current = normalize_note(
        LEGACY.replace(
            "contextStatus: not-generated",
            f"contextStatus: current\ncontextSourceFingerprint: {FINGERPRINT}\nsheet: 'yes'",
        )
    )
    # Notes written before hashes were quoted and before double quotes replaced single.
    earlier = current.replace(f'"{FINGERPRINT}"', FINGERPRINT).replace(
        'sheet: "yes"', "sheet: 'yes'"
    )
    assert earlier != current
    root = tmp_path / "notes"
    root.mkdir()
    note = root / "book.md"
    note.write_bytes(earlier.encode())
    changes, counts = note_migration.plan(root)
    assert counts["changed"] == 1
    note_migration.apply(root, tmp_path / "backup", changes, counts)
    assert note.read_bytes() == current.encode()
    assert note_migration.plan(root)[1]["changed"] == 0


def test_migration_dry_run_backup_verification_and_second_run(tmp_path, capsys):
    root = tmp_path / "notes"
    root.mkdir()
    note = root / "book.xlsx.md"
    note.write_bytes(LEGACY.encode())
    untouched = root / "index.md"
    untouched.write_text("# User text", encoding="utf-8")
    backup = tmp_path / "backup"
    assert note_migration.main(["--json", "--root", str(root), "--backup-dir", str(backup), "--dry-run"]) == 0
    report = json.loads(capsys.readouterr().out)
    assert report["changed"] == 1 and report["skipped"] == 1
    assert not backup.exists() and note.read_bytes() == LEGACY.encode()
    assert note_migration.main(["--json", "--root", str(root), "--backup-dir", str(backup)]) == 0
    report = json.loads(capsys.readouterr().out)
    assert report["written"] == report["verified"] == 1
    assert next((backup / "files").glob("*.md")).read_bytes() == LEGACY.encode()
    assert untouched.read_text() == "# User text"
    assert note_migration.plan(root)[1]["changed"] == 0
    assert "book.xlsx.md" not in (backup / "report.json").read_text()


def test_migration_conflict_prevents_all_writes(tmp_path):
    root = tmp_path / "notes"
    root.mkdir()
    (root / "a.md").write_text(LEGACY, encoding="utf-8")
    (root / "b.md").write_text(
        LEGACY.replace("date:", "created: 2000-01-01T00:00:00Z\ndate:"), encoding="utf-8"
    )
    before = {p: p.read_bytes() for p in root.iterdir()}
    with pytest.raises(ValueError, match="Cannot normalize"):
        note_migration.plan(root)
    assert before == {p: p.read_bytes() for p in root.iterdir()}


def test_migration_rolls_back_partial_failure(tmp_path, monkeypatch):
    root = tmp_path / "notes"
    root.mkdir()
    for name in ("a.md", "b.md"):
        (root / name).write_bytes(LEGACY.encode())
    changes, counts = note_migration.plan(root)
    real_replace = note_migration._replace
    calls = []

    def fail_second(path, content):
        calls.append(path)
        if len(calls) == 2:
            raise OSError("synthetic write failure")
        real_replace(path, content)

    monkeypatch.setattr(note_migration, "_replace", fail_second)
    backup = tmp_path / "backup"
    with pytest.raises(OSError):
        note_migration.apply(root, backup, changes, counts)
    assert all(p.read_bytes() == LEGACY.encode() for p in root.iterdir())
    assert json.loads((backup / "report.json").read_text())["restored"] == 1


def test_migration_refuses_concurrent_edit(tmp_path):
    root = tmp_path / "notes"
    root.mkdir()
    note = root / "book.md"
    note.write_bytes(LEGACY.encode())
    changes, counts = note_migration.plan(root)
    note.write_bytes(b"Concurrent user edit")
    backup = tmp_path / "backup"
    with pytest.raises(ValueError, match="changed after planning"):
        note_migration.apply(root, backup, changes, counts)
    assert not backup.exists() and note.read_bytes() == b"Concurrent user edit"
