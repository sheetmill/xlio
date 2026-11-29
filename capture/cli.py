"""The command line of every capture script: an explicit action, parsed with ``argparse``.

A script never drives Excel by default: run without an action it prints its usage and exits
with an error, ``--help`` prints the usage, and an unknown action or argument is an error.
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Callable, Sequence
from pathlib import Path

Action = tuple[Callable[..., object], Sequence[str], str]
"""An action: its function, its arguments' specs, and a line of help. A spec is ``name`` (a
word), ``name:path`` (a path), ``name=a|b|c`` (one of the choices), ``name...`` (any number of
words, passed as a list), ``name*`` (any number of words, passed joined by spaces) or
``--name*`` (an option taking any number of words, passed joined; empty when not given)."""


def main(doc: str | None, actions: dict[str, Action], argv: Sequence[str] | None = None) -> None:
    """Run the action ``argv`` names, printing what it returns unless that is ``None``."""
    parser = argparse.ArgumentParser(
        description=doc, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    sub = parser.add_subparsers(dest="action", metavar="ACTION", required=True)
    for name, (_, specs, help_text) in actions.items():
        action = sub.add_parser(name, help=help_text, description=help_text)
        for spec in specs:
            if spec.startswith("--"):
                action.add_argument(spec.rstrip("*"), nargs="*", default=[])
            elif spec.endswith(("...", "*")):
                action.add_argument(spec.rstrip(".*"), nargs="*")
            elif "=" in spec:
                key, _, choices = spec.partition("=")
                action.add_argument(key, choices=choices.split("|"))
            else:
                action.add_argument(spec.partition(":")[0])
    args = parser.parse_args(sys.argv[1:] if argv is None else argv)
    function, specs, _ = actions[args.action]
    values: list[object] = []
    for spec in specs:
        key = spec.lstrip("-").rstrip(".*").partition("=")[0].partition(":")[0]
        value = getattr(args, key)
        if spec.endswith("*") and not spec.endswith("..."):
            value = " ".join(value)
        elif spec.endswith(":path"):
            value = Path(value)
        values.append(value)
    result = function(*values)
    if result is not None:
        print(result)
