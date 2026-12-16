"""Publish checks for every skills/<name>/SKILL.md.

1. Valid YAML frontmatter with ``name`` (matching the folder) and ``description``.
2. No references to MCP servers or REST/HTTP APIs: the skills run the CLI only.
3. Every ``excel-toolkit <command> --flag`` written in a SKILL.md exists in ``cli.py``.
"""

from __future__ import annotations

import re
import shlex
from pathlib import Path

import pytest
import yaml

from excel_toolkit.cli import build_parser

ROOT = Path(__file__).resolve().parents[1]
SKILL_FILES = sorted((ROOT / "skills").glob("*/SKILL.md"))
EXPECTED = {
    "excel-toolkit-router", "executive-summary-builder", "formula-debugger", "messy-export-normalizer",
    "model-health-auditor", "scenario-sensitivity-builder", "two-sheet-reconciler",
}
FORBIDDEN = [
    r"\bMCP\b", r"model context protocol", r"fastmcp", r"\bREST\b", r"\bfastapi\b", r"\buvicorn\b",
    r"\bendpoints?\b", r"https?://", r"\bHTTP\b", r"\bcurl\b", r"\bweb ?hook", r"\bAPI\b",
]


def frontmatter(path: Path) -> dict:
    text = path.read_text(encoding="utf-8")
    assert text.startswith("---\n"), f"{path} must open with YAML frontmatter"
    end = text.index("\n---\n", 4)
    data = yaml.safe_load(text[4:end])
    assert isinstance(data, dict)
    return data


def subcommands() -> dict:
    parser = build_parser()
    action = next(a for a in parser._actions if a.__class__.__name__ == "_SubParsersAction")
    return {name: {s for a in sp._actions for s in a.option_strings} for name, sp in action.choices.items()}


def documented_commands(text: str) -> list[list[str]]:
    """Every `excel-toolkit ...` invocation, from code blocks and inline code."""
    found = []
    for block in re.findall(r"```(?:bash|sh)?\n(.*?)```", text, flags=re.S):
        for line in block.splitlines():
            if line.strip().startswith("excel-toolkit "):
                found.append(shlex.split(line.strip()))
    for span in re.findall(r"`(excel-toolkit [^`]+)`", text):
        found.append(span.split())
    return found


def test_all_seven_skills_present() -> None:
    assert {p.parent.name for p in SKILL_FILES} == EXPECTED


@pytest.mark.parametrize("path", SKILL_FILES, ids=lambda p: p.parent.name)
def test_frontmatter(path: Path) -> None:
    data = frontmatter(path)
    assert set(data) >= {"name", "description"}
    assert data["name"] == path.parent.name
    assert re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", data["name"]) and len(data["name"]) <= 64
    assert isinstance(data["description"], str) and 50 <= len(data["description"]) <= 1024
    assert "<" not in data["description"] and ">" not in data["description"]


@pytest.mark.parametrize("path", SKILL_FILES, ids=lambda p: p.parent.name)
def test_no_server_or_api_references(path: Path) -> None:
    text = path.read_text(encoding="utf-8")
    hits = [pat for pat in FORBIDDEN if re.search(pat, text, flags=re.I if pat.islower() else 0)]
    assert hits == []


@pytest.mark.parametrize("path", SKILL_FILES, ids=lambda p: p.parent.name)
def test_documented_cli_matches_parser(path: Path) -> None:
    commands = subcommands()
    calls = documented_commands(path.read_text(encoding="utf-8"))
    assert calls, f"{path.parent.name} documents no excel-toolkit command"
    for call in calls:
        name = call[1]
        assert name in commands, f"unknown command {name!r} in {path.parent.name}"
        for token in call[2:]:
            if token.startswith("--"):
                flag = token.split("=", 1)[0]
                assert flag in commands[name], f"{name} has no {flag} (in {path.parent.name})"


@pytest.mark.parametrize("path", SKILL_FILES, ids=lambda p: p.parent.name)
def test_documented_examples_parse(path: Path) -> None:
    """Full code-block examples parse with the real parser (placeholders aside)."""
    parser = build_parser()
    text = path.read_text(encoding="utf-8")
    for block in re.findall(r"```(?:bash|sh)?\n(.*?)```", text, flags=re.S):
        for line in block.splitlines():
            if line.strip().startswith("excel-toolkit "):
                args = shlex.split(line.strip())[1:]
                parser.parse_args(args)  # raises SystemExit on any mismatch


def test_flags_listed_in_prose_exist() -> None:
    """Flags quoted on their own (e.g. `--keep-duplicates`) belong to some command."""
    every_flag = set().union(*subcommands().values())
    for path in SKILL_FILES:
        for flag in re.findall(r"`(--[a-z][a-z0-9-]*)", path.read_text(encoding="utf-8")):
            assert flag in every_flag, f"{flag} in {path.parent.name} is not a CLI flag"


def test_publish_checklist_lists_every_skill() -> None:
    text = (ROOT / "PUBLISH_CHECKLIST.md").read_text(encoding="utf-8")
    for name in EXPECTED:
        assert f"| `skills/{name}/` | `{name}` |" in text
