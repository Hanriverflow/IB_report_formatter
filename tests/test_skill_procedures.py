"""The authoring skills' procedures stay in step with the runner (hangeul-gosu H14).

Both skill files (the installed plugin's and the source checkout's) tell the
host what to do for each kind of request and how to hand the result over.
They are instructions, not code, so these tests only keep what they name
true: the sections exist in both files, every runner option they write is an
option the runner takes, and every result entry and warning they name is one
the runner produces.
"""

import inspect
import re
from pathlib import Path

import pytest

import ib_render_media
from scripts import agent_render, plugin_runtime
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT

SKILLS = {
    "plugin": PROJECT_ROOT / "skills/ib-document/SKILL.md",
    "checkout": PROJECT_ROOT / ".agents/skills/ib-document/SKILL.md",
}
# Options of `uv` itself that the commands in the skills also write.
UV_OPTIONS = {"--no-project", "--python", "--locked", "--version"}
RESULT_ENTRIES = [
    "unresolved_markers",
    "abbreviation_reuse",
    "office_notation",
    "render_warnings",
    "text_changes",
    "locked_text",
    "term_variants",
    "required_items",
    "prose_style",
    "identifier_shapes",
]


@pytest.fixture(scope="module")
def result(tmp_path_factory: pytest.TempPathFactory) -> dict:
    folder = tmp_path_factory.mktemp("skill")
    source = folder / "draft.md"
    source.write_text("---\nprofile: plain\ntitle: 가상 문서\n---\n\n본문이다.\n", encoding="utf-8")
    return render_document(str(source), str(folder / "render-01"))


@pytest.mark.parametrize("name", SKILLS)
def test_the_skill_has_every_procedure_section(name: str) -> None:
    text = SKILLS[name].read_text(encoding="utf-8")
    headings = re.findall(r"^#{2,3} (.+)$", text, re.MULTILINE)
    for heading in (
        "Choose the procedure",
        "Revise part of a draft",
        "Declared checks",
        "Handoff note",
    ):
        assert headings.count(heading) == 1
    # The four requests, the order of precedence and the four lists of the note.
    for request in ("Author from source", "Convert only", "Revise part of a draft", "Check only"):
        assert f"| **{request}**" in text
    assert text.index("the user's words in this conversation") < text.index("this skill's defaults")
    for item in ("Changed", "To decide", "To fill", "Not touched"):
        assert f"- **{item}:**" in text


@pytest.mark.parametrize("name", SKILLS)
def test_every_option_the_skill_writes_is_taken_by_the_runner(name: str) -> None:
    text = SKILLS[name].read_text(encoding="utf-8")
    written = set(re.findall(r"(?<![\w-])--[a-z][a-z-]+", text)) - UV_OPTIONS
    assert {"--output-dir", "--previous-docx", "--locked-text", "--document-checks"} <= written
    module = plugin_runtime if name == "plugin" else agent_render
    taken = set(re.findall(r'add_argument\(\s*"(--[a-z-]+)"', inspect.getsource(module)))
    assert written <= taken


@pytest.mark.parametrize("name", SKILLS)
def test_every_result_entry_the_skill_names_is_in_the_result(name: str, result: dict) -> None:
    text = SKILLS[name].read_text(encoding="utf-8")
    for entry in RESULT_ENTRIES:
        assert f"`{entry}`" in text
        assert entry in result
    assert result["text_changes"]["status"] == "not_requested"
    for word in (
        "`status: compared`",
        "`changes`",
        "`missing`",
        "`nearest`",
        "`locked_part`",
        "`shown_part`",
        "`too_short`",
    ):
        assert word in text


@pytest.mark.parametrize("name", SKILLS)
def test_the_warning_the_skill_quotes_is_the_engines(name: str) -> None:
    text = SKILLS[name].read_text(encoding="utf-8")
    quoted = "Image with location data (EXIF GPS)"
    assert f"`{quoted}`" in text
    assert f'"{quoted}: ' in inspect.getsource(ib_render_media).replace('f"', '"')


def test_both_skills_give_the_same_procedures() -> None:
    def section(path: Path, heading: str) -> str:
        text = path.read_text(encoding="utf-8")
        body = text.split(f"\n{heading}\n", 1)[1]
        return re.split(r"\n#{2,3} ", body, maxsplit=1)[0].strip()

    plugin, checkout = SKILLS["plugin"], SKILLS["checkout"]
    assert section(plugin, "### Handoff note") == section(checkout, "### Handoff note")
    # The request table differs only in the name of the authoring section.
    table = section(plugin, "## Choose the procedure")
    assert table.replace("Author from source", "X") == section(
        checkout, "## Choose the procedure"
    ).replace("Prepare the document", "X").replace("Author from source", "X")
    steps = [
        re.sub(
            r"```sh\n.*?\n```", "```sh```", section(path, "## Revise part of a draft"), flags=re.S
        )
        for path in (plugin, checkout)
    ]
    assert steps[0] == steps[1]
    assert section(plugin, "## Declared checks") == section(checkout, "## Declared checks")
