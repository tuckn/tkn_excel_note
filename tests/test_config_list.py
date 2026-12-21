from __future__ import annotations

import json
from pathlib import Path

import pytest

import excel_catalog_pipeline.cli as cli_module
import excel_catalog_pipeline.config as config_module
from excel_catalog_pipeline.config_display import config_lines


@pytest.fixture(autouse=True)
def isolated_configuration(monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(Path, "home", lambda: tmp_path / "home")
    monkeypatch.setattr(config_module, "global_config_path", lambda: tmp_path / "user.yaml")


def test_config_lines_copyable_paths_containers_and_control_characters():
    assert config_lines({
        "path": r"C:\Users\ExampleUser\My Documents\profiles",
        "items": [{"active": True}, False, None],
        "empty_list": [],
        "empty_mapping": {},
        "files": ("one.yaml", "two.yaml"),
        "text": "日本語 = value\r\n\t\b\f\x00\x1b\x85\u2028",
        "key\n": "",
    }) == [
        r"path=C:\Users\ExampleUser\My Documents\profiles",
        "items[0].active=true", "items[1]=false", "items[2]=null",
        "empty_list=[]", "empty_mapping={}", "files[0]=one.yaml", "files[1]=two.yaml",
        r"text=日本語 = value\r\n\t\b\f\u0000\u001b\u0085\u2028", r"key\n=",
    ]


def test_config_list_builtin_defaults_and_json_agree(capsys):
    assert cli_module.main(["config", "list"]) == 0
    listing = capsys.readouterr()
    assert "config.sources={}" in listing.out.splitlines()
    lines = listing.out.splitlines()
    assert "config.generation.prompt_profile_dirs=[]" in lines
    assert "config.generation.limits.max_images=24" in lines
    assert "config.cover.enabled=true" in lines
    assert "config.cover.sheet=null" in lines
    assert "config.cover.image.subdir=thumbnails" in lines
    assert "config.sync.max_extracted_text_chars=12000" in lines
    assert not any(
        line.startswith(("config.thumbnails.", "config.sync.delete_missing_notes"))
        for line in lines
    )
    assert "loaded_sources=[]" in listing.out.splitlines()
    assert "[INFO] Showing resolved configuration" in listing.err
    assert "[SUCCESS]" not in listing.err
    assert cli_module.main(["--quiet", "config", "list", "--json"]) == 0
    captured = capsys.readouterr()
    payload = json.loads(captured.out)
    assert listing.out == "\n".join(config_lines(payload)) + "\n"
    assert payload["config"]["loadedConfigFiles"] == []
    assert set(payload["winning_sources"].values()) == {"built-in"}
    assert payload["effective_schema_version"] == "3.0.0"
    assert payload["supported_schema_versions"] == ">=3.0.0,<3.1.0"
    assert payload["selected_generator"] is None
    assert payload["selected_prompt_profile"] == "default-ja"
    assert captured.err == ""
    assert len(captured.out.splitlines()) == 1


@pytest.mark.parametrize("json_output", [False, True])
def test_config_list_readonly_does_not_load_references_profiles_or_secrets(
    monkeypatch, tmp_path, capsys, json_output
):
    config = tmp_path / "user.yaml"
    config.write_text('''schema_version: "3.0.0"
sources:
  example:
    workbooks: {dir: absent-workbooks}
    notes: {dir: absent-notes}
generation:
  default_generator: example
  generators:
    example:
      genai_profile: absent-bridge-profile
      prompt_profile: absent-prompt-profile
      reference:
        files: [absent-reference.txt]
      overrides:
        azure:
          api_key_env: EXAMPLE_API_KEY
''', encoding="utf-8")
    monkeypatch.setenv("EXAMPLE_API_KEY", "private-value-must-not-appear")
    for name in ("init_user_config", "write_report", "run_export", "run_pull", "run_ai_pull"):
        monkeypatch.setattr(cli_module, name, lambda *args, **kwargs: pytest.fail("Unexpected write"))
    before = {str(path): (path.read_bytes(), path.stat().st_mtime_ns)
              for path in tmp_path.rglob("*") if path.is_file()}
    directories = {str(path) for path in tmp_path.rglob("*") if path.is_dir()}
    assert cli_module.main(["config", "list", *(["--json"] if json_output else [])]) == 0
    captured = capsys.readouterr()
    after = {str(path): (path.read_bytes(), path.stat().st_mtime_ns)
             for path in tmp_path.rglob("*") if path.is_file()}
    assert before == after
    assert directories == {str(path) for path in tmp_path.rglob("*") if path.is_dir()}
    assert "private-value-must-not-appear" not in captured.out + captured.err
    assert "EXAMPLE_API_KEY" in captured.out
    if json_output:
        payload = json.loads(captured.out)
        assert payload["selected_generator"] == "example"
        assert payload["selected_prompt_profile"] == "absent-prompt-profile"
        assert payload["selected_genai_profile"] == "absent-bridge-profile"
        assert "migrated" not in payload["loaded_sources"][0]
        assert payload["winning_sources"]["generation.generators.example.reference.files[0]"] == str(config)


def test_config_list_tracks_each_layer_and_replaced_source_defaults(tmp_path, capsys):
    user = tmp_path / "user.yaml"
    local = tmp_path / ".tkn" / "excel_note" / "config.yaml"
    local.parent.mkdir(parents=True)
    explicit = tmp_path / "explicit.yaml"
    user.write_text('''schema_version: "3.0.0"
sources:
  replaced:
    workbooks: {dir: old-input, recursive: true}
    notes: {dir: old-output}
sync: {max_extracted_text_chars: 100}
generation: {limits: {max_images: 5}, prompt_profile_dirs: [old-profile]}
''', encoding="utf-8")
    local.write_text('''schema_version: "3.0.0"
sources:
  replaced:
    workbooks: {dir: new-input}
    notes: {dir: new-output}
generation: {prompt_profile_dirs: [new-profile]}
''', encoding="utf-8")
    explicit.write_text('schema_version: "3.0.0"\nsync: {max_extracted_text_chars: 300}\n', encoding="utf-8")
    assert cli_module.main(["--config", str(explicit), "config", "list", "--json"]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert [entry["path"] for entry in payload["loaded_sources"]] == list(map(str, [user, local, explicit]))
    assert [entry["schema_version"] for entry in payload["loaded_sources"]] == ["3.0.0", "3.0.0", "3.0.0"]
    assert payload["config"]["sync"]["max_extracted_text_chars"] == 300
    assert payload["config"]["sources"]["replaced"]["workbooks"]["recursive"] is False
    origins = payload["winning_sources"]
    assert origins["schema_version"] == "built-in"
    assert origins["generation.limits.max_images"] == str(user)
    assert origins["generation.limits.max_cells"] == "built-in"
    assert origins["generation.prompt_profile_dirs[0]"] == str(local)
    assert origins["generation.overrides"] == "built-in"
    assert origins["sync.max_extracted_text_chars"] == str(explicit)
    assert origins["sources.replaced.workbooks.dir"] == str(local)
    assert origins["sources.replaced.notes.dir"] == str(local)
    assert origins["sources.replaced.workbooks.recursive"] == "built-in"
    assert origins["sources.replaced.workbooks.include[0]"] == "built-in"


def test_config_list_tracks_nested_cover_image_and_missing_version(tmp_path, capsys):
    config = tmp_path / "user.yaml"
    config.write_text('''sources:
  example:
    workbooks: {dir: input}
    notes: {dir: output, template: tkn-obsidian-v1}
cover:
  image: {max_edge: 480}
''', encoding="utf-8")
    assert cli_module.main(["config", "list", "--json"]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["loaded_sources"][0]["schema_version"] is None
    assert payload["config"]["sources"]["example"]["notes"]["template"] == "tkn-obsidian-v1"
    assert payload["config"]["cover"]["image"]["max_edge"] == 480
    assert payload["winning_sources"]["sources.example.workbooks.dir"] == str(config)
    assert payload["winning_sources"]["sources.example.notes.dir"] == str(config)
    assert payload["winning_sources"]["cover.image.max_edge"] == str(config)
    assert payload["winning_sources"]["cover.image.format"] == "built-in"


@pytest.mark.parametrize("json_output", [False, True])
@pytest.mark.parametrize(
    "contents",
    [
        'schema_version: "9.0.0"\n',
        'schema_version: "2.2.0"\n',
        'unknown: true\n',
        'thumbnails: {max_edge: 480}\n',
        'sources:\n  example:\n    workbooks_dir: input\n    notes: {dir: output}\n',
    ],
)
def test_config_list_rejects_invalid_config_without_writes(tmp_path, capsys, contents, json_output):
    path = tmp_path / "user.yaml"
    path.write_text(contents, encoding="utf-8")
    assert cli_module.main(["config", "list", *(["--json"] if json_output else [])]) == 3
    captured = capsys.readouterr()
    assert (json.loads(captured.out)["status"] == "config-error") if json_output else "status=config-error" in captured.out
    assert "[ERROR]" in captured.err
    assert "Traceback" not in captured.err
    assert path.read_text(encoding="utf-8") == contents
    assert list(tmp_path.iterdir()) == [path]


def test_config_list_help_and_removed_show(capsys):
    parser = cli_module.build_parser()
    with pytest.raises(SystemExit) as help_exit:
        parser.parse_args(["config", "list", "--help"])
    assert help_exit.value.code == 0
    help_text = capsys.readouterr().out
    assert "key=value" in help_text and "--json" in help_text
    assert "Does not create or update files" in help_text
    with pytest.raises(SystemExit) as show_exit:
        parser.parse_args(["config", "show"])
    assert show_exit.value.code == 2


@pytest.mark.parametrize(
    ("text", "version", "reasons"),
    [
        ('schema_version: "3.1.0"\n', "3.1.0", [("schema_version_unsupported", None)]),
        ('schema_version: "2.0.0"\n', "2.0.0", [("schema_version_unsupported", None)]),
        ("schema_version: 3.0\n", "3.0", [("schema_version_invalid", None)]),
        (
            'schema_version: "3.1.0"\nnew_b: 1\nnew_a: 1\n',
            "3.1.0",
            [("unknown_key", "new_a"), ("unknown_key", "new_b")],
        ),
        ("sync: {new: 1}\n", None, [("unknown_key", "sync.new")]),
        ("cover: {new: 1}\n", None, [("unknown_key", "cover.new")]),
        ("cover: {image: {new: 1}}\n", None, [("unknown_key", "cover.image.new")]),
        ("cover: {image: {123: 1}}\n", None, [("unknown_key", "cover.image.123")]),
        ("1: 1\nnew: 1\n", None, [("unknown_key", "1"), ("unknown_key", "new")]),
        ("schema_version: [3, 0]\n", None, [("schema_version_invalid", None)]),
        ('schema_version: "\\uD800"\n', None, [("schema_version_invalid", None)]),
        (f"schema_version: 0x{'f' * 4000}\n", None, [("schema_version_invalid", None)]),
        (
            "generation: {generators: {a: {generators: {b: {new: 1}}}}}\n",
            None,
            [("unknown_key", "generation.generators.a.generators")],
        ),
        ("generation: {limits: {new: 1}}\n", None, [("unknown_key", "generation.limits.new")]),
        (
            "generation: {generators: {a: {overrides: {new: 1}}}}\n",
            None,
            [("unknown_key", "generation.generators.a.overrides.new")],
        ),
        (
            "genai_profiles: {a: {cli: {new: 1}}}\n",
            None,
            [("unknown_key", "genai_profiles.a.cli.new")],
        ),
        (
            "sources: {a: {workbooks: {dir: x}, notes: {dir: y, new: 1}}}\n",
            None,
            [("unknown_key", "sources.a.notes.new")],
        ),
        (
            "sources: {a: {workbooks: {dir: x}, notes: {dir: y}, generation: {new: 1}}}\n",
            None,
            [("unknown_key", "sources.a.generation.new")],
        ),
        (
            'sources: {"\\uD800": {generation: {new: 1}}}\n',
            None,
            [("unknown_key", "sources.\\ud800.generation.new")],
        ),
        ("sync: {max_extracted_text_chars: 0}\n", None, []),
        ("sync: [\n", None, []),
    ],
)
def test_config_errors_name_the_file_and_the_reason(tmp_path, capsys, text, version, reasons):
    path = tmp_path / "user.yaml"
    path.write_text(text, encoding="utf-8")
    assert cli_module.main(["config", "list", "--json"]) == 3
    payload = json.loads(capsys.readouterr().out)
    assert payload["status"] == "config-error" and payload["message"]
    assert payload["configPath"] == str(path)
    expected = [
        {
            "code": code,
            **({} if key is None else {"key": key}),
            "path": str(path),
            "schema_version": version,
            "supported_schema_versions": ">=3.0.0,<3.1.0",
        }
        for code, key in reasons
    ]
    assert payload.get("config_errors", []) == expected


def test_newer_patch_of_the_schema_version_is_read(tmp_path, capsys):
    (tmp_path / "user.yaml").write_text('schema_version: "3.0.7"\n', encoding="utf-8")
    assert cli_module.main(["config", "list", "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["loaded_sources"][0]["schema_version"] == "3.0.7"
