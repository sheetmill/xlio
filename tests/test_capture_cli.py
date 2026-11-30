"""Every capture script takes an explicit action: none drives Excel by default.

Each entry point under ``capture/`` hands its command line to ``capture.cli.main``, which parses
it with ``argparse``: no action prints the usage and fails, ``--help`` prints it, and an unknown
action or argument fails. The scripts themselves are never run here.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture import cli

CAPTURE = Path(__file__).parent.parent / "capture"
SCRIPTS = sorted(p for p in CAPTURE.glob("*.py") if '__name__ == "__main__"' in p.read_text())


@pytest.mark.parametrize("path", SCRIPTS, ids=lambda p: p.stem)
def test_each_entry_point_parses_an_explicit_action(path):
    main = path.read_text().split('if __name__ == "__main__":', 1)[1]
    assert re.match(r"\s*cli\.main\(__doc__, \{", main), path.name


def test_the_command_line_needs_an_action_and_refuses_others(capsys):
    ran: list[object] = []
    actions: dict[str, cli.Action] = {
        "go": (
            lambda a, b, c, d: ran.append((a, b, c, d)),
            ["a:path", "b=x|y", "c*", "--d*"],
            "go",
        ),
    }
    for argv, code in (([], 2), (["nonsense"], 2), (["--help"], 0), (["go", "p", "z"], 2)):
        with pytest.raises(SystemExit) as exit_:
            cli.main("doc", actions, argv)
        assert exit_.value.code == code, argv
    assert ran == []
    cli.main("doc", actions, ["go", "p", "y", "two", "words", "--d", "a", "b"])
    assert ran == [(Path("p"), "y", "two words", "a b")]
    capsys.readouterr()


ACTION = re.compile(r'^\s*"([\w-]+)": \(', re.M)
USAGE = re.compile(r"python -m capture\.(\w+)(?:[ \t]+(\S+))?")


def _actions(path: Path) -> set[str]:
    return set(ACTION.findall(path.read_text().split('if __name__ == "__main__":', 1)[1]))


def test_every_usage_line_names_a_registered_action():
    actions = {p.stem: _actions(p) for p in SCRIPTS}
    found = 0
    for path in sorted(CAPTURE.glob("*.py")):
        doc = re.match(r'\s*(?:#.*\n\s*)*"""(.*?)"""', path.read_text(), re.S)
        for module, word in USAGE.findall(doc[1] if doc else ""):
            found += 1
            assert module in actions, (path.name, module)
            assert word in actions[module], (path.name, module, word)
    assert found > len(SCRIPTS)
