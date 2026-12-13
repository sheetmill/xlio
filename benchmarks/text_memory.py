"""The memory ``xlio.read_csv`` takes as a ratio to the file's size, behind ``ReadLimits``.

    uv run python benchmarks/text_memory.py [--sizes 8 32 64] [--out benchmarks/text_memory.txt]

Generates text files of two kinds in a scratch folder: **short** distinct fields (four to six
characters, ten to a row, every one different: the most cells and strings a byte can make), and
**ordinary** rows (an id, a name, a date, an amount and a sentence of words). Each file is read in a
child process of its own, its cells walked as a caller walks them; the child's peak resident memory,
less that of a child that only imports xlio, is the reading's cost. Then each kind at 32 MiB is read
under ``ReadLimits.UNTRUSTED``, and a third kind, **long** distinct fields of 34 characters,
as many as the limits' million cells take in 32 MiB: the peaks, refused or not, bound what an
untrusted text file can take.
Prints, and writes to ``--out``, one line per run.
"""

from __future__ import annotations

import argparse
import datetime
import platform
import random
import subprocess
import sys
import tempfile
from pathlib import Path

_MIB = 1 << 20
_CHILD = r"""
import resource, sys
import xlio
mode, path = sys.argv[1], sys.argv[2]
if mode == "read":
    limits = xlio.ReadLimits.UNTRUSTED if sys.argv[3] == "untrusted" else None
    try:
        book = xlio.read_csv(path, limits=limits)
        cells = sum(1 for sheet in book for _ in sheet.cells())
        outcome = f"read {cells} cells"
    except Exception as exc:
        outcome = f"refused: {type(exc).__name__}"
else:
    outcome = "baseline"
peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
peak *= 1 if sys.platform == "darwin" else 1024  # bytes on macOS, KiB elsewhere
print(peak, outcome)
"""
_WORDS = ["north", "south", "east", "west", "apple", "pear", "plum", "order", "paid", "open",
          "closed", "note", "sent", "kept", "late", "early", "full", "part", "store", "web",
          "phone", "total"]  # fmt: skip


def _short(path: Path, size: int) -> None:
    rng = random.Random(1)
    with path.open("w", encoding="utf-8", newline="") as f:
        written, n = 0, 0
        while written < size:
            row = []
            for _ in range(10):
                n += 1
                row.append(f"{n:x}"[::-1].rjust(rng.randint(4, 6), "q"))
            line = ",".join(row) + "\r\n"
            f.write(line)
            written += len(line)


def _long(path: Path, size: int) -> None:
    """Distinct fields of 34 characters: 32 MiB of them just under a million cells."""
    with path.open("w", encoding="utf-8", newline="") as f:
        written, n = 0, 0
        while written < size:
            row = []
            for _ in range(10):
                n += 1
                row.append(f"{n:x}".rjust(34, "q"))
            line = ",".join(row) + "\r\n"
            f.write(line)
            written += len(line)


def _ordinary(path: Path, size: int) -> None:
    rng = random.Random(2)
    start = datetime.date(2020, 1, 1)
    with path.open("w", encoding="utf-8", newline="") as f:
        f.write("Id,Name,Date,Amount,Comment\r\n")
        written, n = 0, 0
        while written < size:
            n += 1
            day = start + datetime.timedelta(days=rng.randint(0, 2000))
            words = " ".join(rng.choice(_WORDS) for _ in range(rng.randint(3, 9)))
            line = (f"{n},{rng.choice(_WORDS).title()} {rng.choice(_WORDS).title()},"
                    f"{day:%m/%d/%Y},{rng.uniform(0, 10000):.2f},{words}\r\n")  # fmt: skip
            f.write(line)
            written += len(line)


def _peak(*args: str) -> tuple[int, str]:
    out = subprocess.run([sys.executable, "-c", _CHILD, *args], capture_output=True, text=True,
                         check=True).stdout.split(maxsplit=1)  # fmt: skip
    return int(out[0]), out[1].strip()


def main() -> None:
    """Measure every run, print each line and write them all to ``--out``."""
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--sizes", type=int, nargs="+", default=[8, 32, 64], help="MiB")
    parser.add_argument("--out", type=Path, default=Path(__file__).with_suffix(".txt"))
    args = parser.parse_args()
    import xlio

    lines = [f"# xlio {xlio.__version__}, Python {platform.python_version()}, "
             f"{platform.system()} {platform.machine()}, {datetime.date.today()}",
             "kind\tMiB\tlimits\tpeak MiB above baseline\tratio to size\toutcome"]  # fmt: skip
    base, _ = _peak("baseline", "")
    with tempfile.TemporaryDirectory() as folder:
        runs = [(k, s, "default") for k in ("short", "ordinary") for s in args.sizes]
        runs += [(k, 32, "untrusted") for k in ("short", "ordinary", "long")]
        for kind, mib, limits in runs:
            path = Path(folder) / f"{kind}_{mib}.csv"
            if not path.exists():
                make = {"short": _short, "ordinary": _ordinary, "long": _long}[kind]
                make(path, mib * _MIB - 4096)  # under the size, as a limit takes it
            size = path.stat().st_size
            peak, outcome = _peak("read", str(path), limits)
            extra = peak - base
            lines.append(f"{kind}\t{mib}\t{limits}\t{extra / _MIB:.0f}\t{extra / size:.1f}\t"
                         f"{outcome}")  # fmt: skip
            print(lines[-1], flush=True)
    args.out.write_text("\n".join(lines) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
