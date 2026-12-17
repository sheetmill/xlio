"""The watchdog itself: a run past its limit is stopped, quickly, and said to be."""

import contextlib
import os
import signal
import subprocess
import sys
import time
from pathlib import Path

import pytest

from tests.watchdog import GIB, bounded, in_child, run

ROOT = Path(__file__).resolve().parents[1]


def allocate(gib):
    data = bytearray(int(gib * GIB))
    data[::4096] = b"x" * len(data[::4096])  # touched, so it is really resident
    time.sleep(60)  # held: a process that frees it again can finish between two samples
    return len(data)


def double(value):
    return 2 * value


def fails():
    raise ValueError("from the child")


def test_a_command_past_the_limit_is_killed():
    # 1 GiB in steps of 64 MiB, so the watchdog's samples land between steps even on a busy
    # machine (one allocation of 1 GiB once finished before a sample, with checks running beside).
    code = (
        "import time\nheld = []\nfor _ in range(16):\n"
        "    b = bytearray(64 << 20); b[::4096] = b'x' * len(b[::4096]); held.append(b)\n"
        "    time.sleep(0.05)\ntime.sleep(60)\nprint('done')"
    )
    result = run([sys.executable, "-c", code], limit=GIB // 8)
    assert result.killed.startswith("used")
    assert "done" not in result.output
    assert result.peak < GIB


def test_a_command_past_its_time_is_killed():
    result = run([sys.executable, "-c", "import time; time.sleep(60)"], seconds=0.2)
    assert result.killed == "still running after 0 s"


def test_a_child_that_stays_small_is_left_alone():
    assert in_child(double, 21) == 42


def test_a_bomb_in_a_child_fails_the_test():
    with pytest.raises(AssertionError, match="past the limit"):
        in_child(allocate, 1, limit=GIB // 8)


def test_a_failure_in_a_child_is_reported():
    with pytest.raises(AssertionError, match="from the child"):
        in_child(fails)


@bounded
def test_a_bounded_test_runs_in_another_process():
    assert "tests.watchdog" in sys.argv or "--call" in sys.argv


HOLD = "import os, sys, time; open(sys.argv[1], 'w').write(str(os.getpid())); time.sleep(60)"


def _alive(pid):
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    return True


@pytest.mark.parametrize("sig", [signal.SIGTERM, signal.SIGKILL], ids=["SIGTERM", "SIGKILL"])
def test_what_it_runs_dies_with_the_watchdog(tmp_path, sig):
    # A time limit around the watchdog (gtimeout) must not leave the command running unwatched.
    pid_file = tmp_path / "pid"
    command = [sys.executable, "-m", "tests.watchdog", "--", sys.executable, "-c", HOLD]
    watchdog = subprocess.Popen([*command, str(pid_file)], cwd=ROOT)
    deadline = time.monotonic() + 20
    while not (pid_file.exists() and pid_file.read_text()):
        assert time.monotonic() < deadline, "the command did not start"
        time.sleep(0.05)
    child = int(pid_file.read_text())
    os.kill(watchdog.pid, sig)
    watchdog.wait()
    deadline = time.monotonic() + 10
    while _alive(child):
        if time.monotonic() > deadline:
            os.kill(child, signal.SIGKILL)
            pytest.fail("the command outlived the watchdog")
        time.sleep(0.05)


def test_a_finished_run_leaves_nothing_behind():
    result = run([sys.executable, "-c", "print('done')"])
    assert result.returncode == 0
    assert "done" in result.output


def test_the_session_watcher_does_not_hold_a_caller_s_pipe():
    # A caller that captures the run's output waits for the pipe to close before it reaps the
    # run; the watcher must not wait for the run's (zombie) process while holding that pipe.
    started = time.monotonic()
    result = subprocess.run(
        [sys.executable, "-c", "from tests.watchdog import watch_session; watch_session()"],
        cwd=ROOT,
        capture_output=True,
        timeout=30,
        check=False,
    )
    assert result.returncode == 0
    assert time.monotonic() - started < 10


# The sizes: read directly (libproc on macOS, /proc on Linux), the figure ps reports.

HOLDS = (
    "import subprocess, sys, time\n"
    "b = bytearray(200 << 20); b[::4096] = b'x' * len(b[::4096])\n"
    "other = subprocess.Popen([sys.executable, '-c', 'import time; time.sleep(60)'])\n"
    "print('ready', other.pid, flush=True); time.sleep(60)\n"
)


def _ps_rss(pid):
    out = subprocess.run(["ps", "-o", "rss=", "-p", str(pid)], capture_output=True, text=True)
    return int(out.stdout.split()[0]) * 1024


@pytest.fixture
def holding():
    """A group of its own: a process holding 200 MB and a second one it started."""
    from tests import watchdog

    if watchdog._reader() is None:
        pytest.skip("no direct read on this system")
    process = subprocess.Popen(
        [sys.executable, "-c", HOLDS], stdout=subprocess.PIPE, text=True, start_new_session=True
    )
    try:
        line = process.stdout.readline().split()
        assert line[0] == "ready"
        yield process.pid, int(line[1])
    finally:
        os.killpg(process.pid, signal.SIGKILL)
        process.wait()


def _steady(read, ps):
    """``read()`` between two equal ``ps()``: the sizes did not move meanwhile."""
    for _ in range(20):
        before, found, after = ps(), read(), ps()
        if before == after:
            return found, before
        time.sleep(0.05)
    pytest.fail("the sizes kept moving")


def test_the_direct_read_gives_each_process_s_size_as_ps_does(holding):
    from tests import watchdog

    direct = watchdog._reader()
    for pid in holding:
        found, ps = _steady(lambda pid=pid: direct.process(pid), lambda pid=pid: _ps_rss(pid))
        assert found // 1024 * 1024 == ps, (direct.name, pid, found, ps)
    big, _ = _steady(lambda: direct.process(holding[0]), lambda: _ps_rss(holding[0]))
    assert big > 200 << 20


def test_the_direct_read_sums_the_group_as_ps_does(holding):
    # ps gives each process's size in whole KiB: the group's sum within a KiB a member.
    from tests import watchdog

    direct = watchdog._reader()
    found, ps = _steady(lambda: direct.group(holding[0]), lambda: watchdog._ps_group(holding[0]))
    assert 0 <= found - ps < 1024 * len(holding), (direct.name, found, ps)
    assert watchdog._sample(holding[0])[1] == direct.name


def test_a_gone_process_and_group_read_as_gone(holding):
    from tests import watchdog

    direct = watchdog._reader()
    process = subprocess.Popen([sys.executable, "-c", "pass"], start_new_session=True)
    process.wait()
    assert direct.process(process.pid) is None
    assert direct.group(process.pid) == 0


def test_an_exited_process_not_yet_reaped_reads_as_gone():
    from tests import watchdog

    process = subprocess.Popen([sys.executable, "-c", "pass"])
    deadline = time.monotonic() + 10
    while watchdog._process(process.pid) is not None:  # a zombie until waited for
        assert time.monotonic() < deadline, "an exited process still read as running"
        time.sleep(0.05)
    process.wait()


@pytest.fixture(params=["direct", "ps"])
def sampler(request, monkeypatch):
    """Each test using it runs with the direct read, then with ps forced (WATCHDOG_SAMPLER)."""
    from tests import watchdog

    if request.param == "ps":
        monkeypatch.setenv("WATCHDOG_SAMPLER", "ps")
        return "ps"
    direct = watchdog._reader()
    if direct is None:
        pytest.skip("no direct read on this system")
    return direct.name


def test_a_command_past_the_limit_is_killed_whichever_read(sampler):
    code = (
        "import time\nheld = []\nfor _ in range(16):\n"
        "    b = bytearray(64 << 20); b[::4096] = b'x' * len(b[::4096]); held.append(b)\n"
        "    time.sleep(0.05)\ntime.sleep(60)\nprint('done')"
    )
    result = run([sys.executable, "-c", code], limit=GIB // 8)
    assert result.killed.startswith("used")
    assert result.killed.endswith(f"(sizes read by {sampler})")
    assert result.sampler == sampler


def test_a_child_past_one_gib_is_killed_whichever_read(sampler):
    # The test limit itself (TEST_LIMIT, 1 GiB): a child holding 1.25 GiB fails its test.
    from tests.watchdog import TEST_LIMIT

    assert TEST_LIMIT == GIB
    with pytest.raises(
        AssertionError, match=rf"past the limit of 1\.0 GiB \(sizes read by {sampler}"
    ):
        in_child(allocate, 1.25)


def test_a_failing_direct_read_falls_back_to_ps(monkeypatch):
    from tests import watchdog

    class Broken:
        name = "broken"

        def group(self, group):
            raise OSError("no answer")

        def process(self, pid):
            raise OSError("no answer")

    monkeypatch.setattr(watchdog, "_DIRECT", [Broken()])
    result = run([sys.executable, "-c", "import time; time.sleep(0.2)"])
    assert result.sampler == "ps"
    assert watchdog._process(os.getpid()) > 0


def test_the_session_watcher_kills_a_run_past_its_limit_whichever_read(sampler, tmp_path):
    # watch_session's loop (the 4 GiB limit for a whole run), at a smaller limit: the process it
    # watches is killed once it holds more.
    from tests import watchdog

    code = (
        "import time\nb = bytearray(256 << 20); b[::4096] = b'x' * len(b[::4096])\ntime.sleep(60)\n"
    )
    process = subprocess.Popen([sys.executable, "-c", code], stderr=subprocess.DEVNULL)
    try:
        watchdog._watch_process(process.pid, GIB // 8)
        assert process.wait(timeout=10) == -signal.SIGKILL
    finally:
        with contextlib.suppress(ProcessLookupError):
            process.kill()
        process.wait()
    assert watchdog.LIMIT == 4 * GIB
