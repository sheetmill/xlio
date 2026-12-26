"""Run the release checks on a committed tree, the slow ones at the same time.

    python3 tools/release_checks.py [--ref REF] [--work DIR] [--linux 3.11 3.14]
        [--linux-image TEMPLATE] [--consumer PATH[@REF][+PATH[@REF]...] ...]
        [--timeout SECONDS] [--linux-timeout SECONDS]

The tree of ``--ref`` (``HEAD`` by default) is exported with ``git archive`` into ``--work`` (a
new directory; by default a temporary one, kept for its logs; not one under the home directory,
whose path the candidate wheel's would put into the consumers' copies, where their tests refuse
one). The wheel and the sdist are built there first, in an environment holding nothing but ``uv``
on its ``PATH``, as CI's build job builds them. Then every other check starts at once (the Linux
versions in turn, below), each in its own copy, writing its own log under ``<work>/logs``:

- ``suite``: the full suite with ``--tier slow``;
- ``lint``: ruff (check and format) and mypy;
- ``docs``: Sphinx with ``-n -W``;
- ``doc-check``: ``tools/doc_check.py``, the docs and changelog against the source and tests;
- ``no-openpyxl``: the suite in an environment without openpyxl, where its tests skip;
- ``sdist``: the sdist installed alone with pytest, its own tests run from the unpacked sdist;
- ``wheel``: the wheel installed alone and imported;
- ``linux-<version>``: the slow tier in a ``linux/amd64`` container for each ``--linux``
  version (Docker; the tree is streamed in, so nothing needs mounting), the versions one after
  another, beside the other checks: two containers at once share Docker's CPUs and memory, and
  one of them could run past its time limit;
- ``consumer-<name>[-<ref>]``: each ``--consumer``, a package that depends on xlio, cloned at
  its ``REF`` (its ``main`` by default, never the branch its own checkout is on) and made what
  the consumer's next release would be (:func:`retarget`): its xlio pin moved to the candidate's
  minor, xlio taken from the candidate wheel (and every other dependency's requirement on xlio
  overridden, as their next releases will move too), its other path sources made absolute; then
  locked, synced from that lock, and its suite run. After ``+``, the packages it needs that are
  not released yet (``../dependent@main+../xlrecalc+../xlformat``): each one's wheel is built from
  its ``REF`` (its ``main`` by default) and taken in place of the released one.

Each check is a single process (the containers share Docker's own CPU
and memory limits), so the machine's peak is the sum of a handful of test runs.

The lock lets one run at a time on a machine start Linux containers, so that two runs do not
share Docker's CPU and memory and time out: with any ``--linux`` version, the run takes
``~/.linux-check.lock`` (a directory made with ``mkdir``, an ``owner`` file in it naming the run)
before its checks start, waiting while another run holds it, and removes it when they end, on an
error or a termination signal too. The wait has
no time limit: a run killed outright (``kill -9``, a machine shut down) leaves the lock behind;
once no run is going, read its ``owner`` file and remove the directory
(``rm -r ~/.linux-check.lock``).

Prints a line per check (pass or fail, seconds, the last summary line of its log), then the
wall-clock time against the sum of the checks' own times, writes the same lines to
``<work>/summary.txt``, and exits 1 if any check failed. Each check is stopped after
``--timeout`` seconds, a Linux one after ``--linux-timeout``. A run stopped by a time limit, Ctrl+C
or a termination signal removes its Linux containers.
"""

from __future__ import annotations

import argparse
import concurrent.futures
import contextlib
import datetime
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
LINUX_IMAGE = "ghcr.io/astral-sh/uv:python{version}-bookworm-slim"
LINUX_LOCK = Path.home() / ".linux-check.lock"
SUMMARY = re.compile(r"\b(passed|failed|error|errors|skipped)\b|PASSED|FAILED|Traceback")


@dataclass
class Check:
    """A check: a bash script, its directory and its environment (``None``: this one's)."""

    name: str
    script: str  # run by bash with pipefail, in cwd
    cwd: Path
    env: dict[str, str] | None = None
    container: str = ""  # the Docker container the script runs, by name


@dataclass
class Result:
    """A check's outcome."""

    name: str
    ok: bool
    seconds: float
    summary: str


def bare_env() -> dict[str, str]:
    """An environment with only ``uv`` and the system's own tools on ``PATH``."""
    uv = shutil.which("uv")
    if uv is None:
        sys.exit("uv is not on PATH")
    return {"HOME": os.environ["HOME"], "PATH": f"{Path(uv).parent}:/usr/bin:/bin"}


def run(check: Check, logs: Path, timeout: float) -> Result:
    """Run a check, its output to its log, within ``timeout`` seconds."""
    log = logs / f"{check.name}.log"
    start = time.monotonic()
    with log.open("w", encoding="utf-8") as out:
        try:
            done = subprocess.run(
                ["bash", "-c", "set -o pipefail\n" + check.script],
                cwd=check.cwd,
                env=check.env,
                stdout=out,
                stderr=subprocess.STDOUT,
                stdin=subprocess.DEVNULL,
                timeout=timeout,
                check=False,
            )
            ok = done.returncode == 0
        except subprocess.TimeoutExpired:
            out.write(f"\ntimed out after {timeout:.0f} s\n")
            ok = False
        finally:
            remove_container(check)
    seconds = time.monotonic() - start
    lines = log.read_text(encoding="utf-8", errors="replace").splitlines()
    matched = [line for line in lines if SUMMARY.search(line)]
    summary = (matched or lines or [""])[-1].strip()
    return Result(check.name, ok, seconds, summary[:150])


def remove_container(check: Check) -> None:
    """Stop and remove a check's container: ending its ``docker run`` leaves it running."""
    if check.container:
        subprocess.run(["docker", "rm", "-f", check.container], capture_output=True, check=False)


def export(ref: str, into: Path) -> None:
    """The tree of ``ref``, written into the new directory ``into``."""
    into.mkdir(parents=True)
    archive = subprocess.run(["git", "archive", ref], cwd=HERE, capture_output=True, check=True)
    subprocess.run(["tar", "-x", "-C", str(into)], input=archive.stdout, check=True)


def checks(args: argparse.Namespace, work: Path, src: Path, dist: Path) -> list[Check]:
    """Every check after the build, each with its own copy of the tree."""
    wheel = next(dist.glob("*.whl"))
    sdist = next(dist.glob("*.tar.gz"))
    out: list[Check] = []

    def copy(name: str) -> Path:
        path = work / name
        shutil.copytree(src, path)
        return path

    out.append(Check("suite", "uv sync -q --locked && uv run pytest -q --tier slow",
                     copy("suite")))  # fmt: skip
    out.append(Check("lint", "uv sync -q --locked && uv run ruff check . && "
                     "uv run ruff format --check . && uv run mypy", copy("lint")))  # fmt: skip
    out.append(Check("docs", "uv sync -q --locked --group docs && uv run --group docs "
                     "sphinx-build -q -n -W --keep-going docs docs/_build/html && echo docs built",
                     copy("docs")))  # fmt: skip
    out.append(Check("doc-check", f"python3 tools/doc_check.py --git {HERE} --ref {args.ref}",
                     copy("doc-check")))  # fmt: skip
    plain = copy("no-openpyxl")
    out.append(Check(
        "no-openpyxl",
        f"uv sync -q --locked --group dev && uv pip uninstall -q -p {plain}/.venv openpyxl && "
        "uv run --no-sync pytest -q",
        plain,
    ))  # fmt: skip
    sd = work / "sdist"
    out.append(Check(
        "sdist",
        f"uv venv -q {sd}/env && uv pip install -q -p {sd}/env {sdist} pytest && "
        f"mkdir {sd}/src && tar xzf {sdist} -C {sd}/src && cd {sd}/src/*/ && "
        f"{sd}/env/bin/python -m pytest -q -p no:cacheprovider",
        work,
    ))  # fmt: skip
    wh = work / "wheel"
    out.append(Check(
        "wheel",
        f"uv venv -q {wh} && uv pip install -q -p {wh} {wheel} && {wh}/bin/python -I -c "
        "'import xlio; assert len(xlio.presets.names()) == 144; "
        "print(\"imports\", xlio.__version__)'",
        work,
        bare_env(),
    ))  # fmt: skip
    for version in args.linux:
        image = args.linux_image.format(version=version)
        inner = (
            "set -o pipefail; apt-get -qq update >/dev/null && apt-get -qq install -y procps "
            ">/dev/null && mkdir /w && tar -x -C /w && cd /w && "
            f"uv sync -q --locked --group dev --python {version} && uv run --no-sync python -c "
            '"import sys, platform; print(sys.version.split()[0], platform.machine())" && '
            "uv run --no-sync pytest -q -p no:cacheprovider --tier slow -o faulthandler_timeout=300"
        )
        container = f"xlio-checks-{version}-{os.getpid()}"
        out.append(Check(
            f"linux-{version}",
            f"git -C {HERE} archive {args.ref} | docker run -i --rm --name {container} "
            f"--platform linux/amd64 {image} bash -c '{inner}'",
            work,
            container=container,
        ))  # fmt: skip
    for given in args.consumer:
        spec, *needed = given.split("+")
        repo, ref = _at(spec)
        name = repo.name + (f"-{re.sub(r'[^A-Za-z0-9]+', '-', ref)}" if ref else "")
        clone = work / f"consumer-{name}"
        wheels = work / f"consumer-{name}.wheels"
        built = "".join(_checkout(*_at(n), wheels / "src" / _at(n)[0].name)
                        + f"uv build -q --wheel -o {wheels} && " for n in needed)  # fmt: skip
        out.append(Check(
            f"consumer-{name}",
            f"{built}{_checkout(repo, ref, clone)}"
            f"python3 {Path(__file__).resolve()} --retarget {clone} {repo} {wheel}"
            f"{f' {wheels}/*.whl' if needed else ''} && "
            "uv lock -q && uv sync -q --locked && "
            "uv run --no-sync python -c 'import xlio; print(\"xlio\", xlio.__version__)' && "
            "uv run --no-sync pytest -q -p no:cacheprovider",
            work,
        ))  # fmt: skip
    return out


def _at(spec: str) -> tuple[Path, str]:
    """A repository and its ref, of ``PATH[@REF]``."""
    path, _, ref = spec.partition("@")
    return Path(path).resolve(), ref


def _checkout(repo: Path, ref: str, into: Path) -> str:
    """The commands that clone ``repo`` at ``ref`` and go there, its commit printed."""
    return (
        f"git clone -q {repo} {into} && cd {into} && "
        f"(git checkout -q --detach origin/{ref or 'main'} 2>/dev/null || "
        f"git checkout -q --detach {ref or 'main'}) && "
        f"git log -1 --format='{repo.name} %h %s' && "
    )


# a path source, whole: its name, its path and the rest of its table (``editable = true``)
_SOURCE = re.compile(r'(?m)^(\w[\w.-]*)\s*=\s*\{\s*path\s*=\s*"([^"]+)"[^}\n]*\}')


def retarget(clone: Path, repo: Path, wheel: Path, *others: Path) -> None:
    """Make a consumer's copy depend on the candidate as its next release will.

    In ``clone/pyproject.toml``: the ``xlio==X.Y.*`` pin becomes the candidate's minor; xlio's
    source becomes the wheel, and an ``override-dependencies`` entry holds every other package
    to that pin (a released sibling still pins the last minor); every other relative path source
    is resolved from ``repo``, the consumer's own checkout. ``others``: the wheels of unreleased
    packages, each its package's source, whatever version any package asks of it. Prints the lines
    it changed.
    """
    pyproject = clone / "pyproject.toml"
    text = pyproject.read_text(encoding="utf-8")
    minor = ".".join(wheel.name.split("-")[1].split(".")[:2])
    pin = f"xlio=={minor}.*"
    text, count = re.subn(r"xlio==\d+\.\d+\.\*", pin, text)
    if not count:
        sys.exit(f"{pyproject}: no xlio pin")
    wheels = {"xlio": wheel, **{w.name.split("-")[0]: w for w in others}}

    def source(m: re.Match[str]) -> str:
        if m[1] in wheels:  # a wheel is a file: no ``editable``, which uv takes for folders only
            return f'{m[1]} = {{ path = "{wheels[m[1]]}" }}'
        target = Path(m[2])
        return m[0] if target.is_absolute() else m[0].replace(m[2], str((repo / target).resolve()))

    text = _SOURCE.sub(source, text)
    missing = [f'{name} = {{ path = "{w}" }}' for name, w in wheels.items()
               if not re.search(rf"(?m)^{name}\s*=\s*\{{\s*path", text)]  # fmt: skip
    if missing:
        lines = "\n".join(missing)
        if re.search(r"(?m)^\[tool\.uv\.sources\]", text):
            text = re.sub(
                r"(?m)^\[tool\.uv\.sources\]\n", f"[tool.uv.sources]\n{lines}\n", text, count=1
            )
        else:
            text += f"\n[tool.uv.sources]\n{lines}\n"
    held = ", ".join(f'"{pin if name == "xlio" else name}"' for name in wheels)
    override = f"override-dependencies = [{held}]"
    if re.search(r"(?m)^\[tool\.uv\]", text):
        text = re.sub(r"(?m)^\[tool\.uv\]\n", f"[tool.uv]\n{override}\n", text, count=1)
    else:
        text += f"\n[tool.uv]\n{override}\n"
    pyproject.write_text(text, encoding="utf-8")
    for line in text.splitlines():
        if "xlio" in line or "path =" in line:
            print("pyproject:", line.strip())


@contextlib.contextmanager
def linux_lock(lock: Path, owner: str, wait: float = 30) -> Iterator[None]:
    """Hold ``lock`` (made with ``mkdir``, ``owner`` in its ``owner`` file) while the block runs."""
    told = False
    while True:
        try:
            lock.mkdir()
            break
        except FileExistsError:
            if not told:
                held = lock / "owner"
                by = held.read_text().strip() if held.exists() else "unknown"
                print(f"waiting for {lock}, held by: {by}", flush=True)
                told = True
            time.sleep(wait)
    try:
        (lock / "owner").write_text(owner + "\n")
        yield
    finally:
        shutil.rmtree(lock, ignore_errors=True)


def _terminated(signum: int, frame: object) -> None:
    raise SystemExit(128 + signum)  # so that the lock is removed on the way out


def main(argv: list[str] | None = None) -> int:
    """Build, then run the other checks at once, the Linux ones in turn; 1 if any failed."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--ref", default="HEAD", help="the commit to check (default HEAD)")
    parser.add_argument("--work", type=Path, help="a new directory for the copies and logs")
    parser.add_argument("--linux", nargs="*", default=["3.11", "3.14"], metavar="VERSION",
                        help="Python versions to run on Linux (none to skip)")  # fmt: skip
    parser.add_argument("--linux-image", default=LINUX_IMAGE,
                        help="the image, with {version} (default %(default)s)")  # fmt: skip
    parser.add_argument("--consumer", action="append", default=[],
                        metavar="PATH[@REF][+PATH[@REF]...]",
                        help="a dependent package's repository to test the wheel with, and the "
                        "unreleased packages it needs")  # fmt: skip
    parser.add_argument("--timeout", type=float, default=1800, help="seconds per check")
    parser.add_argument("--linux-timeout", type=float, default=1200,
                        help="seconds per Linux check (default 1200)")  # fmt: skip
    parser.add_argument("--retarget", nargs="+", type=Path,
                        help=argparse.SUPPRESS)  # fmt: skip
    args = parser.parse_args(argv)
    if args.retarget:
        retarget(*args.retarget)
        return 0

    start = time.monotonic()
    work = args.work.resolve() if args.work else Path(tempfile.mkdtemp(prefix="xlio-release-"))
    work.mkdir(parents=True, exist_ok=True)
    logs = work / "logs"
    logs.mkdir()
    src = work / "src"
    export(args.ref, src)
    commit = subprocess.run(["git", "rev-parse", "--short", args.ref], cwd=HERE,
                            capture_output=True, text=True, check=True).stdout.strip()  # fmt: skip
    print(f"checking {commit} in {work}", flush=True)

    dist = work / "dist"
    build = Check(
        "build",
        f'echo "ruff on PATH: [$(command -v ruff)]" && uv build -q -o {dist} && '
        f"uvx -q twine check --strict {dist}/*",
        src,
        bare_env(),
    )
    results = [run(build, logs, args.timeout)]
    print(f"{'pass' if results[0].ok else 'FAIL'}  {results[0].seconds:6.0f} s  build  "
          f"{results[0].summary}", flush=True)  # fmt: skip
    if results[0].ok:
        todo = checks(args, work, src, dist)
        signal.signal(signal.SIGTERM, _terminated)
        owner = (f"xlio tools/release_checks.py {commit}, pid {os.getpid()}, "
                 f"{datetime.datetime.now().isoformat(timespec='seconds')}")  # fmt: skip
        locked = (linux_lock(LINUX_LOCK, owner) if any(c.name.startswith("linux-") for c in todo)
                  else contextlib.nullcontext())  # fmt: skip
        linux = [c for c in todo if c.name.startswith("linux-")]
        others = [c for c in todo if not c.name.startswith("linux-")]

        def report(r: Result) -> Result:
            print(f"{'pass' if r.ok else 'FAIL'}  {r.seconds:6.0f} s  {r.name}  {r.summary}",
                  flush=True)  # fmt: skip
            return r

        stopped = threading.Event()

        def in_turn() -> list[Result]:  # the Linux versions one after another
            return [report(run(c, logs, args.linux_timeout)) for c in linux
                    if not stopped.is_set()]  # fmt: skip

        def alone(check: Check) -> list[Result]:
            return [report(run(check, logs, args.timeout))]

        workers = len(others) + (1 if linux else 0)
        with locked, concurrent.futures.ThreadPoolExecutor(max_workers=max(workers, 1)) as pool:
            futures = [pool.submit(alone, c) for c in others]
            if linux:
                futures.append(pool.submit(in_turn))
            try:
                for future in concurrent.futures.as_completed(futures):
                    results.extend(future.result())
            except BaseException:  # stopped: the containers too, which outlive their clients
                stopped.set()
                for check in linux:
                    remove_container(check)
                raise
    wall = time.monotonic() - start
    total = sum(r.seconds for r in results)
    last = f"wall clock {wall:.0f} s; the checks' own times sum to {total:.0f} s; logs in {logs}"
    print(last)
    (work / "summary.txt").write_text(
        f"checking {commit}\n"
        + "".join(f"{'pass' if r.ok else 'FAIL'}  {r.seconds:6.0f} s  {r.name}  {r.summary}\n"
                  for r in results)
        + last + "\n", encoding="utf-8",
    )  # fmt: skip
    return 0 if all(r.ok for r in results) else 1


if __name__ == "__main__":
    sys.exit(main())
