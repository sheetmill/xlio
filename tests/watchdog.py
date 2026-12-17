"""Run something that may try to use too much memory, and stop it before it does.

A test that feeds crafted input to the package must not be able to exhaust the machine if a guard
regresses. ``bounded`` runs a test in a child process and fails it when the child's memory passes a
limit. ``watch_session`` covers every other test, by stopping the whole run. Both sample the size
of the process group with ``ps``: a thread could not do this, since one huge allocation holds the
interpreter's lock, and ``ulimit -v`` is not a limit on macOS. A size is the resident size ``ps``
reports (``ps -o rss=``), summed over the group, read directly where the system allows: through
libproc on macOS (the group's processes, then each one's task info, the figure ``ps`` reads) and
``/proc`` on Linux (each process's group in its ``stat``, its resident pages in its ``statm``,
the figure procps's ``ps`` reads), in this process,
with no child. Where the direct read fails, or ``WATCHDOG_SAMPLER=ps`` is set, ``ps`` is run
instead, as before; ``Result.sampler`` and the command line's report say which read each run used.

What the watchdog runs dies with it. The command runs in a session of its own, so that the whole
group can be killed; if the watchdog were killed in turn (a time limit around it, say), the command
would live on with no limit at all. A guardian process holds the read end of a pipe whose only
writer is the watchdog: when the watchdog dies, by any signal, SIGKILL included, the kernel closes
the pipe, and the guardian kills the command's group. A watchdog that ends normally first writes a
byte, and the guardian leaves the group alone.

    uv run python -m tests.watchdog -- uv run pytest   # anything else, under the same limit
"""

from __future__ import annotations

import contextlib
import ctypes
import ctypes.util
import functools
import importlib
import os
import pickle
import signal
import subprocess
import sys
import tempfile
import time
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

GIB = 1 << 30
LIMIT = 4 * GIB
"""What anything may use. A run past it is killed, and that is a finding: the same input would
do the same again."""
TEST_LIMIT = 1 * GIB
"""What one crafted case may use: far more than a refusal needs, and quickly reached by a bomb."""
TEST_SECONDS = 120.0
_SAMPLE = 0.02
_ROOT = Path(__file__).resolve().parents[1]


def _group_size(group: int) -> int:
    """Bytes resident in a process group, or 0 when it is gone (what ``ps -o rss=`` reports)."""
    return _sample(group)[0]


def _sample(group: int) -> tuple[int, str]:
    """The group's resident bytes, and the read that gave them: the direct one, else ``ps``."""
    direct = _reader()
    if direct is not None:
        try:
            return direct.group(group), direct.name
        except Exception:  # any failure of the direct read: ps, as before
            pass
    return _ps_group(group), "ps"


def _ps_group(group: int) -> int:
    listing = subprocess.run(
        ["ps", "-A", "-o", "pgid=,rss="], capture_output=True, text=True, check=False
    ).stdout
    total = 0
    for line in listing.splitlines():
        fields = line.split()
        if len(fields) == 2 and int(fields[0]) == group:
            total += int(fields[1]) * 1024
    return total


def _process(pid: int) -> int | None:
    """One process's resident bytes; ``None`` when it is gone or exited and not yet reaped."""
    direct = _reader()
    if direct is not None:
        try:
            return direct.process(pid)
        except Exception:  # any failure of the direct read: ps, as before
            pass
    fields = subprocess.run(
        ["ps", "-o", "stat=,rss=", "-p", str(pid)], capture_output=True, text=True, check=False
    ).stdout.split()
    if len(fields) != 2 or fields[0].startswith("Z"):
        return None
    return int(fields[1]) * 1024


class _Libproc:
    """macOS: ``proc_listpids`` for a group's processes, ``proc_pidinfo`` for each one's size.

    ``ps`` reads a process's resident size from the same task info (``pti_resident_size``). A
    process exited and not yet reaped has no task info (``ESRCH``, as for one that is gone): it
    counts 0 in a group, as ``ps`` shows it, and reads as gone on its own.
    """

    name = "libproc"
    _PGRP_ONLY, _TASKINFO, _ESRCH = 2, 4, 3  # sys/proc_info.h, sys/errno.h

    def __init__(self) -> None:
        found = ctypes.util.find_library("proc")
        if found is None:
            raise OSError("no libproc")
        self._lib = ctypes.CDLL(found, use_errno=True)
        self._lib.proc_listpids.argtypes = [
            ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p, ctypes.c_int
        ]  # fmt: skip
        self._lib.proc_pidinfo.argtypes = [
            ctypes.c_int, ctypes.c_int, ctypes.c_uint64, ctypes.c_void_p, ctypes.c_int
        ]  # fmt: skip
        self._task = ctypes.create_string_buffer(96)  # struct proc_taskinfo
        self.group(os.getpgrp())  # a library that does not answer fails here, not in a run

    def process(self, pid: int) -> int | None:
        task = self._task
        ctypes.set_errno(0)
        if self._lib.proc_pidinfo(pid, self._TASKINFO, 0, task, len(task)) == len(task):
            return int.from_bytes(task.raw[8:16], sys.byteorder)  # pti_resident_size
        if ctypes.get_errno() == self._ESRCH:
            return None
        raise OSError(ctypes.get_errno(), "proc_pidinfo")

    def group(self, group: int) -> int:
        size = self._lib.proc_listpids(self._PGRP_ONLY, group, None, 0)
        if size < 0:
            raise OSError(ctypes.get_errno(), "proc_listpids")
        slots = size // ctypes.sizeof(ctypes.c_int) + 64  # room for members started meanwhile
        pids = (ctypes.c_int * slots)()
        size = self._lib.proc_listpids(self._PGRP_ONLY, group, pids, ctypes.sizeof(pids))
        if size < 0:
            raise OSError(ctypes.get_errno(), "proc_listpids")
        members = pids[: size // ctypes.sizeof(ctypes.c_int)]
        return sum(self.process(pid) or 0 for pid in members if pid)


class _Procfs:
    """Linux: each process's group from ``/proc/PID/stat`` and its resident pages from
    ``/proc/PID/statm``, which ``ps`` reports (procps-ng; ``stat``'s own count can lag it)."""

    name = "/proc"

    def __init__(self) -> None:
        self._page = os.sysconf("SC_PAGE_SIZE")
        self.group(os.getpgrp())

    @staticmethod
    def _read(pid: str, part: str) -> bytes | None:
        try:
            with open(f"/proc/{pid}/{part}", "rb") as handle:
                return handle.read()
        except (FileNotFoundError, ProcessLookupError):  # gone
            return None

    def _stat(self, pid: str) -> list[str] | None:
        """The fields after the command's name (state first); ``None`` when the process is gone."""
        text = self._read(pid, "stat")
        return None if text is None else text[text.rindex(b")") + 2 :].decode("ascii").split()

    def _resident(self, pid: str) -> int:
        text = self._read(pid, "statm")
        return 0 if text is None else int(text.split()[1]) * self._page

    def group(self, group: int) -> int:
        total = 0
        for pid in os.listdir("/proc"):
            if pid.isdigit():
                fields = self._stat(pid)
                if fields is not None and int(fields[2]) == group:  # pgrp, field 5
                    total += self._resident(pid)
        return total

    def process(self, pid: int) -> int | None:
        fields = self._stat(str(pid))
        if fields is None or fields[0] == "Z":
            return None
        return self._resident(str(pid))


_DIRECT: list[
    _Libproc | _Procfs | None
] = []  # found on the first sample (the guardian never samples)


def _reader() -> _Libproc | _Procfs | None:
    """The direct read this system offers, or ``None`` (``WATCHDOG_SAMPLER=ps``, or none works):
    ``ps`` then takes every sample."""
    if os.environ.get("WATCHDOG_SAMPLER") == "ps":
        return None
    if not _DIRECT:
        found: _Libproc | _Procfs | None = None
        for kind in (_Libproc, _Procfs) if sys.platform == "darwin" else (_Procfs,):
            try:
                found = kind()
                break
            except Exception:  # not this system's, or it does not answer: the next, then ps
                continue
        _DIRECT.append(found)
    return _DIRECT[0]


@dataclass
class Result:
    """How a watched command ended; ``killed`` says why the watchdog stopped it, if it did."""

    returncode: int
    output: str
    peak: int
    killed: str | None
    sampler: str = "ps"
    """How its sizes were read: ``libproc``, ``/proc`` or ``ps``, joined by ``+`` if a run used
    more than one (a direct read that failed partway)."""


def run(
    command: list[str], *, limit: int = LIMIT, seconds: float = 3600.0, capture: bool = True
) -> Result:
    """Run a command in its own process group, and kill the group past ``limit`` or ``seconds``.

    The group is killed too if this process dies before the command ends (see the module's
    docstring).
    """
    start = time.monotonic()
    with tempfile.TemporaryFile("w+", encoding="utf-8", errors="replace") as log:
        process = subprocess.Popen(
            command,
            stdout=log if capture else None,
            stderr=subprocess.STDOUT if capture else None,
            start_new_session=True,
            cwd=_ROOT,
        )
        alive = _guard(process.pid)
        try:
            peak = 0
            killed = None
            used: set[str] = set()
            while process.poll() is None:
                size, how = _sample(process.pid)
                used.add(how)
                peak = max(peak, size)
                if peak > limit:
                    killed = (
                        f"used {peak / GIB:.1f} GiB, past the limit of {limit / GIB:.1f} GiB"
                        f" (sizes read by {how})"
                    )
                elif time.monotonic() - start > seconds:
                    killed = f"still running after {seconds:.0f} s"
                if killed:
                    os.killpg(process.pid, signal.SIGKILL)
                    break
                time.sleep(_SAMPLE)
            process.wait()
        except BaseException:  # interrupted here: the group must not outlive the watchdog
            with contextlib.suppress(ProcessLookupError):
                os.killpg(process.pid, signal.SIGKILL)
            os.close(alive)
            raise
        os.write(alive, b"x")  # finished: the guardian leaves the group alone
        os.close(alive)
        log.seek(0)
        return Result(process.returncode, log.read(), peak, killed, "+".join(sorted(used)) or "ps")


def _guard(group: int) -> int:
    """Start a guardian that kills ``group`` when this process dies; the pipe end to hold.

    The guardian has a session of its own, so a signal to this process or its group does not
    reach it, and it inherits only the read end: the pipe closes exactly when this process does.
    """
    read, write = os.pipe()
    subprocess.Popen(
        [sys.executable, str(Path(__file__)), "--guard", str(group), str(read)],
        pass_fds=(read,),
        start_new_session=True,
    )
    os.close(read)
    return write


def _guardian(group: int, fd: int) -> None:
    """Wait for the watchdog: a byte means it finished, end of file means it died."""
    try:
        finished = os.read(fd, 1) == b"x"
    except OSError:
        finished = False
    if not finished:
        with contextlib.suppress(ProcessLookupError, PermissionError):
            os.killpg(group, signal.SIGKILL)


def bounded(
    test: Callable[..., Any] | None = None,
    *,
    limit: int = TEST_LIMIT,
    seconds: float = TEST_SECONDS,
) -> Any:
    """Run a test in a child process, and fail it if the child passes ``limit`` or ``seconds``.

    Its fixtures must be values that can be pickled. A test that needs a result in this process
    calls :func:`in_child`.
    """

    def decorate(function: Callable[..., Any]) -> Callable[..., Any]:
        @functools.wraps(function)
        def wrapper(*args: Any, **kwargs: Any) -> None:
            in_child(function, *args, limit=limit, seconds=seconds, **kwargs)

        return wrapper

    return decorate(test) if test is not None else decorate


def in_child(
    function: Callable[..., Any],
    *args: Any,
    limit: int = TEST_LIMIT,
    seconds: float = TEST_SECONDS,
    **kwargs: Any,
) -> Any:
    """``function(*args, **kwargs)``, a module-level function, in a child under the watchdog."""
    with tempfile.TemporaryDirectory() as folder:
        call, answer = Path(folder) / "call", Path(folder) / "answer"
        call.write_bytes(pickle.dumps((args, kwargs)))
        child = [sys.executable, "-m", "tests.watchdog", "--call", function.__module__]
        child += [function.__qualname__, str(call), str(answer)]
        result = run(child, limit=limit, seconds=seconds)
        if result.killed:
            raise AssertionError(
                f"{function.__qualname__} {result.killed}\n{result.output[-2000:]}"
            )
        if result.returncode != 0:
            raise AssertionError(f"{function.__qualname__} failed:\n{result.output[-4000:]}")
        return pickle.loads(answer.read_bytes())


def watch_session(limit: int = LIMIT) -> None:
    """Stop this process, the whole test run, if its memory passes ``limit``.

    The watcher ends when this process does: when it is gone or a zombie. A caller that
    captures the run's output reaps the run only after the output's pipe closes, so the watcher
    holds no pipe but standard error, and stops waiting for a process that has exited but is
    not reaped yet. A test's child under ``bounded`` runs in a session of its own, so killing
    this process does not reach it; its guardian ends it instead.
    """
    subprocess.Popen(
        [sys.executable, str(Path(__file__)), "--session", str(os.getpid()), str(limit)],
        start_new_session=True,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
    )


def _watch_process(pid: int, limit: int) -> None:
    while True:
        size = _process(pid)
        if size is None:
            return  # gone, or exited and waiting to be reaped
        if size > limit:
            sys.stderr.write(
                f"\ntests/watchdog.py: the test run used {size / GIB:.1f} GiB, past the limit of "
                f"{limit / GIB:.1f} GiB, and was killed; the same input would use as much again.\n"
            )
            os.kill(pid, signal.SIGKILL)
            return
        time.sleep(_SAMPLE * 5)


def _call(module: str, name: str, call: str, answer: str) -> None:
    function = importlib.import_module(module)
    for part in name.split("."):
        function = getattr(function, part)
    function = getattr(function, "__wrapped__", function)
    args, kwargs = pickle.loads(Path(call).read_bytes())
    Path(answer).write_bytes(pickle.dumps(function(*args, **kwargs)))


def main(arguments: list[str]) -> int:
    """The command line: ``[--seconds S] -- COMMAND`` runs a command under :data:`LIMIT`, killed
    past ``S`` seconds (3,600 by default; ``inf`` for no time limit)."""
    if arguments[:1] == ["--call"]:
        _call(*arguments[1:5])
        return 0
    if arguments[:1] == ["--guard"]:
        _guardian(int(arguments[1]), int(arguments[2]))
        return 0
    if arguments[:1] == ["--session"]:
        _watch_process(int(arguments[1]), int(arguments[2]))
        return 0
    seconds = 3600.0
    if arguments[:1] == ["--seconds"]:  # a longer cap, or "inf" for none
        seconds, arguments = float(arguments[1]), arguments[2:]
    if arguments[:1] == ["--"]:
        result = run(arguments[1:], seconds=seconds, capture=False)
        if result.killed:
            sys.stderr.write(f"tests/watchdog.py: {result.killed}\n")
        sys.stderr.write(
            f"tests/watchdog.py: peak {result.peak / GIB:.2f} GiB"
            f" (sizes read by {result.sampler})\n"
        )
        return result.returncode
    sys.stderr.write(__doc__ or "")
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
