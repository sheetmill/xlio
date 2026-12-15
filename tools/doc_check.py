"""Check that the docs and the changelog name what the package can raise, warn and deviate in.

    python3 tools/doc_check.py [--git REPO] [--ref REF]

Run from the project's root (``src/<package>/``, ``tests/``, ``docs/``, ``CHANGELOG.md``,
``QUIRKS.md``). Standard library only; prints each missing entry and exits 1, or prints a
summary and exits 0.

- **Codes.** Found in the source, not in a list kept by hand: every public exception and warning
  class (a class whose base's name ends in ``Error``, ``Exception`` or ``Warning``, named in the
  ``__all__`` of a public module: one with no leading underscore in its name or in any folder's
  between it and the package), and every key of a module-level ``CODES`` dict (a registry of notice
  codes, where a package keeps one). Each must appear in the docs (``docs/**/*.md``) and in
  ``CHANGELOG.md``. Every ``warnings.warn`` call must pass one of the package's own warning classes
  as its category, so that what it emits is one of them, or Python's ``DeprecationWarning`` or
  ``PendingDeprecationWarning`` for a deprecation, which the changelog states.
- **Known deviations.** Each ``### `` heading under ``## Known deviations`` in ``QUIRKS.md`` is one.
  Each must be in the docs (its title, or an ``{include}`` of ``../QUIRKS.md``) and, unless it was
  already a heading at the last release tag (or, before any tag has ``QUIRKS.md``, in the commit
  that added it; before any tag has a heading under the section, in the commit that added the first,
  or the headings themselves where they are being added), in ``CHANGELOG.md``. A test marks a
  deviation it allows with the comment ``# known deviation: <title>``, the title exactly as its
  heading; a marker naming no heading fails.

``--git``: the repository to read the baseline from, when the root is a copy without one;
``--ref``: the commit checked (default ``HEAD``).
"""

from __future__ import annotations

import argparse
import ast
import re
import subprocess
import sys
from pathlib import Path

PYTHON_DEPRECATIONS = {"DeprecationWarning", "PendingDeprecationWarning"}
"""Python's own categories a deprecation may use instead of one of the package's warnings."""
MARKER = re.compile(r"#\s*known deviation:\s*(.+?)\s*$")
SECTION = "## Known deviations"


def _python(root: Path) -> list[Path]:
    (package,) = [p for p in (root / "src").iterdir() if (p / "__init__.py").exists()]
    return sorted(package.rglob("*.py"))


def _public(path: Path) -> bool:
    """A public module: no leading underscore in its name, nor in a folder's within the package."""
    package = next(p for p in path.parents if p.parent.name == "src")
    parts = path.relative_to(package).parts
    return not any(p.startswith("_") for p in parts[:-1]) and (
        parts[-1] == "__init__.py" or not parts[-1].startswith("_"))  # fmt: skip


def codes(root: Path) -> tuple[set[str], list[str]]:
    """The public exception and warning classes and registry codes; and bad ``warn`` calls."""
    trees = {path: ast.parse(path.read_text(encoding="utf-8")) for path in _python(root)}
    public = {p for p in trees if _public(p)}
    exported: set[str] = set()
    classes: dict[str, bool] = {}  # name: a warning
    found: set[str] = set()
    for path, tree in trees.items():
        for node in ast.walk(tree):
            targets = (node.targets if isinstance(node, ast.Assign)
                       else [node.target] if isinstance(node, ast.AnnAssign) else [])  # fmt: skip
            names = {t.id for t in targets if isinstance(t, ast.Name)}
            value_node = getattr(node, "value", None)
            if names & {"__all__", "CODES"} and value_node is not None:
                value = ast.literal_eval(value_node) if isinstance(
                    value_node, (ast.List, ast.Tuple, ast.Dict, ast.Set)) else ()  # fmt: skip
                if "CODES" in names:
                    found |= {str(k) for k in value}
                elif path in public:  # a private module's __all__ is not the package's
                    exported |= set(value)
            if isinstance(node, ast.ClassDef):
                bases = [b.id if isinstance(b, ast.Name) else getattr(b, "attr", "")
                         for b in node.bases]  # fmt: skip
                if any(b.endswith(("Error", "Exception", "Warning")) for b in bases):
                    classes[node.name] = any(b.endswith("Warning") for b in bases)
    found |= {name for name in classes if name in exported}
    warnings = {name for name, warning in classes.items() if warning} | PYTHON_DEPRECATIONS
    bad = []
    for path, tree in trees.items():
        for node in ast.walk(tree):
            if (isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
                    and node.func.attr == "warn"):  # fmt: skip
                args = [*node.args[1:2], *(k.value for k in node.keywords if k.arg == "category")]
                if not (args and isinstance(args[0], ast.Name) and args[0].id in warnings):
                    bad.append(f"{path.relative_to(root)}:{node.lineno}: a warning of no class "
                               "of the package's own")  # fmt: skip
    return found, bad


def deviations(root: Path) -> list[str]:
    """The titles of ``QUIRKS.md``'s known deviations."""
    return _titles((root / "QUIRKS.md").read_text(encoding="utf-8"))


def _titles(text: str) -> list[str]:
    if SECTION not in text:
        return []
    section = re.split(r"^## ", text.split(SECTION, 1)[1], flags=re.M)[0]
    return [m.strip() for m in re.findall(r"^### (.+)$", section, re.M)]


def markers(root: Path) -> list[tuple[str, str]]:
    """Each test marker: where it is, and the title it names."""
    out = []
    for path in sorted((root / "tests").rglob("*.py")):
        for n, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            if m := MARKER.search(line):
                out.append((f"{path.relative_to(root)}:{n}", m[1]))
    return out


def _git(repo: Path, *args: str) -> str | None:
    run = subprocess.run(["git", "-C", str(repo), *args], capture_output=True, text=True,
                         check=False)  # fmt: skip
    return run.stdout if run.returncode == 0 else None


def released(repo: Path, ref: str, current: list[str]) -> set[str]:
    """The deviations already released.

    ``QUIRKS.md``'s at the last tag, or before any tag has it, at the commit that added it. Where
    the tag's section holds no heading (an older form, before the headings), those of the first
    commit with headings there, or ``current`` where no commit has them yet: the headings are
    being added.
    """
    tag = (_git(repo, "describe", "--tags", "--abbrev=0", ref) or "").strip()
    text = _git(repo, "show", f"{tag}:QUIRKS.md") if tag else None
    if text is None:
        first = (_git(repo, "log", "--diff-filter=A", "--format=%H", ref, "--", "QUIRKS.md")
                 or "").split()  # fmt: skip
        text = _git(repo, "show", f"{first[-1]}:QUIRKS.md") if first else None
    titles = set(_titles(text or ""))
    if text is not None and SECTION in text and not titles:
        since = f"{tag}..{ref}" if tag else ref
        for commit in (_git(repo, "log", "--reverse", "--format=%H", since, "--", "QUIRKS.md")
                       or "").split():  # fmt: skip
            titles = set(_titles(_git(repo, "show", f"{commit}:QUIRKS.md") or ""))
            if titles:
                return titles
        return set(current)
    return titles


def main(argv: list[str] | None = None) -> int:
    """Print each missing entry and return 1, or a summary and 0."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--git", type=Path, help="the repository, when the root has none")
    parser.add_argument("--ref", default="HEAD")
    args = parser.parse_args(argv)
    root = Path.cwd()
    docs = "\n".join(p.read_text(encoding="utf-8") for p in sorted((root / "docs").rglob("*.md"))
                     if "_build" not in p.parts)  # fmt: skip
    changelog = (root / "CHANGELOG.md").read_text(encoding="utf-8")
    included = re.search(r"\{include\}\s+\.\./QUIRKS\.md", docs) is not None
    missing: list[str] = []
    found, bad = codes(root)
    missing += bad
    for code in sorted(found):
        word = re.compile(rf"\b{re.escape(code)}\b")
        missing += [f"{code}: not in {where}" for where, text in (("the docs", docs),
                    ("CHANGELOG.md", changelog)) if not word.search(text)]  # fmt: skip
    titles = deviations(root)
    old = released(args.git or root, args.ref, titles)
    for title in titles:
        if not included and title not in docs:
            missing.append(f"known deviation {title!r}: not in the docs")
        if title not in old and title not in changelog:
            missing.append(f"known deviation {title!r}: not in CHANGELOG.md")
    marked = markers(root)
    missing += [f"{where}: no known deviation {title!r} in QUIRKS.md"
                for where, title in marked if title not in titles]  # fmt: skip
    for line in missing:
        print(line)
    if missing:
        return 1
    print(f"doc check: {len(found)} codes, {len(titles)} known deviations "
          f"({len(titles) - len(old & set(titles))} since the last release), "
          f"{len(marked)} test markers: all named")  # fmt: skip
    return 0


if __name__ == "__main__":
    sys.exit(main())
