"""The release checks in one command: the benchmark first, alone, then every other check at once.

    uv run python tools/release_checks.py --out OUT [--rev HEAD] [--previous VERSION]
        [--bench-rounds 3] [--bench-only | --skip-bench]
        [--linux 3.11 3.14] [--linux-root DIR] [--linux-platform linux/arm64] [--linux-cap 1200]
        [--linux-lock DIR] [--docker docker]
        [--corpus DIR ...] [--corpus-jobs 6] [--corpus-rev REV] [--baseline FILE] [--snapshot FILE]
        [--modern DIR ...] [--modern-jobs 4] [--modern-baseline FILE] [--modern-snapshot FILE]
        [--consumer DIR[@REF] ...] [--scan COMMAND ...] [--cap 5400]

Run from the repository root. Every check runs on a fresh ``git archive`` of ``--rev`` in a folder
of its own under ``OUT`` with an environment of its own, so the working tree stays free and what is
checked is the commit. A copy is not a repository, and git is kept from finding one around it
(``GIT_CEILING_DIRECTORIES``), so a test that lists the committed files falls back to the copy's own
files wherever ``OUT`` is.

Only speed and memory need a quiet machine, so the benchmark runs first and alone:
``--bench-rounds`` rounds of ``bench/recalc_bench.py`` and ``bench/engine_bench.py`` at 1,000,000
rows, on the workbooks ``bench/gen.py`` wrote into this tree's ``bench/data``. With ``--previous``,
each round runs the release tagged ``v<VERSION>`` (its own copy, its own locked environment, its own
bench scripts) and then the candidate, so the two are measured alternately in one session. Every
run's output is kept (``OUT/bench-<label>-<bench>-<round>.json``) and ``OUT/bench.jsonl`` holds
every run, each labeled ``previous`` or ``candidate`` with its commit. ``--bench-only`` stops after
the benchmark, so the machine can be used again before the rest; ``--skip-bench`` (or
``--bench-rounds 0``) starts with the rest.

Then everything else starts at once, each check under a time cap (``--cap`` seconds), and the
command waits for all of them:

- ``slow``: ``pytest --tier slow`` (the default tier and the costly cases), on 4 workers;
- ``build``: CI's build job, outside ``uv run`` in a shell whose ``PATH`` holds only uv,
  ``/usr/bin`` and ``/bin``: ``uv build``, ``twine check --strict``, the wheel imported in a clean
  environment, the sdist's tests with only pytest installed, so without openpyxl too;
- ``docs``: ``sphinx-build -n -W``, ruff, mypy, and ``tools/doc_check.py`` (the docs and the
  changelog name every public exception, notice code and known deviation);
- ``golden``: ``bench/golden.py`` on this tree's ``bench/data``, its two digests (correctness, not
  timing);
- ``xlformat-newest``: the default tier with the lock upgraded to the newest xlformat released;
- ``linux-<version>``: the default tier in a ``python:<version>-slim`` container per ``--linux``
  version, side by side (the source is unpacked under ``--linux-root``, a folder the container
  runtime can mount; the log prints the interpreter and the machine), each capped at
  ``--linux-cap`` seconds. ``--linux-platform`` defaults to ``linux/arm64``, the machine's own on
  an arm64 Mac: an emulated ``linux/amd64`` takes more than twice as long, and CI's test jobs
  run on x86_64, so only a release whose rows depend on x86_64's last bits needs it here; with
  ``--linux-lock DIR``, the versions run while holding a lock, the directory made by the first to
  start and removed by the last to end, so that two runs of this command on one machine take
  their turns at the container runtime (it waits while the directory exists);
- ``corpus``: ``tools/corpus_compare.py`` over ``--corpus`` with ``--corpus-jobs`` workers, each
  batch under the memory watchdog, compared with ``--baseline`` (and ordered by its times, slowest
  first) and kept as ``--snapshot``. The sweep runs the engine of ``--corpus-rev`` (default
  ``--rev``) with ``--rev``'s tool, so a released commit's baseline can be made by a later tool;
- ``corpus-modern``: the same over a second set, ``--modern`` with ``--modern-jobs`` workers,
  against ``--modern-baseline`` and kept as ``--modern-snapshot``: a baseline each, so that each
  set is compared with its own last sweep (workbooks from about 2001 in the first, newer ones
  with the newer functions in the second);
- ``consumer-<name>``: each ``--consumer`` checkout's own tests (its committed ``HEAD``, or the
  commit or branch after ``@``; all extras), with this package from a wheel of ``--rev``;
- ``scan-<n>``: each ``--scan``, a command of the caller's, run by ``bash`` from this checkout,
  given nothing else; it passes when it exits 0.

The peaks add up: the corpus workers, the test runs and the containers all run at once, so keep
their sum well under the machine's memory. ``OUT/summary.txt`` gets the benchmark's figures, one
line per check (its result, its time, the last lines of its log) and the wall-clock time; each log
is ``OUT/<check>.log``. The exit status is 0 when every check passed.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import shutil
import subprocess
import sys
import tarfile
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


@dataclass
class Check:
    name: str
    run: Callable[[Check], int]
    log: Path = Path()
    seconds: float = 0.0
    code: int | None = None
    lines: list[str] = field(default_factory=list)


class Context:
    def __init__(self, args: argparse.Namespace) -> None:
        self.args = args
        self.out = Path(args.out).resolve()
        self.rev = _rev(args.rev)
        self.archive = _archive(self.rev)
        self.corpus_rev = _rev(args.corpus_rev or args.rev)
        self.cap = args.cap
        self.wheel: Path | None = None

    def tree(self, name: str, parent: Path | None = None, archive: bytes | None = None) -> Path:
        """A fresh copy of the commit (or of ``archive``), in a new folder."""
        folder = (parent or self.out) / f"tree-{name}"
        if folder.exists():
            raise SystemExit(f"{folder} exists: name a new --out")
        folder.mkdir(parents=True)
        with tarfile.open(fileobj=io.BytesIO(archive or self.archive)) as tar:
            tar.extractall(folder, filter="data")
        return folder

    def sh(
        self,
        check: Check,
        script: str,
        cwd: Path,
        env: dict[str, str] | None = None,
        cap: int | None = None,
    ) -> int:
        """Run a bash script under ``set -o pipefail`` and the time cap, its output to the log."""
        cap = cap or self.cap
        with check.log.open("a", encoding="utf-8") as log:
            log.write(f"$ {script}\n")
            log.flush()
            try:
                return subprocess.run(
                    ["bash", "-c", "set -o pipefail; " + script],
                    cwd=cwd,
                    env=env,
                    stdout=log,
                    stderr=subprocess.STDOUT,
                    timeout=cap,
                    check=False,
                ).returncode
            except subprocess.TimeoutExpired:
                log.write(f"CAPPED after {cap} s\n")
                return 124


def _rev(rev: str) -> str:
    return subprocess.run(
        ["git", "rev-parse", rev], cwd=ROOT, capture_output=True, text=True, check=True
    ).stdout.strip()


def _archive(rev: str) -> bytes:
    return subprocess.run(["git", "archive", rev], cwd=ROOT, capture_output=True, check=True).stdout


def _env(folder: Path, **extra: str) -> dict[str, str]:
    """The environment for ``uv`` in a copy: its own project environment, and git kept inside it."""
    env = {k: v for k, v in os.environ.items() if k != "VIRTUAL_ENV"}
    env["UV_PROJECT_ENVIRONMENT"] = str(folder / ".venv")
    env["GIT_CEILING_DIRECTORIES"] = str(folder.parent)
    env.update(extra)
    return env


SYNC = "uv sync -q --locked --group dev"


def slow(ctx: Context, check: Check) -> int:
    t = ctx.tree(check.name)
    script = (
        f"{SYNC} && uv run --no-sync pytest -q -p no:randomly -n 4 --dist loadscope --tier slow"
    )
    return ctx.sh(check, script, t, _env(t))


def build(ctx: Context, check: Check) -> int:
    t = ctx.tree(check.name)
    uv = shutil.which("uv")
    if uv is None:
        raise SystemExit("uv is not on PATH")
    env = {
        "HOME": os.environ["HOME"],
        "PATH": f"{Path(uv).parent}:/usr/bin:/bin",
        "GIT_CEILING_DIRECTORIES": str(t.parent),
    }
    script = (
        'echo "ruff on PATH: [$(command -v ruff)]" && test -z "$(command -v ruff)" && '
        "uv build -q && uvx -q twine check --strict dist/* && "
        "uv venv -q ../wheel-env && uv pip install -q -p ../wheel-env dist/*.whl && "
        '../wheel-env/bin/python -I -c "import xlrecalc; print(xlrecalc.__version__)" && '
        "uv venv -q ../sdist-env && uv pip install -q -p ../sdist-env dist/*.tar.gz pytest && "
        "mkdir ../sdist && tar xzf dist/*.tar.gz -C ../sdist && cd ../sdist/xlrecalc-*/ && "
        "../../sdist-env/bin/python -c 'import importlib.util as u; "
        'assert u.find_spec("openpyxl") is None\' && '
        "../../sdist-env/bin/python -m pytest -q -p no:cacheprovider"
    )
    return ctx.sh(check, script, t, env)


def docs(ctx: Context, check: Check) -> int:
    t = ctx.tree(check.name)
    script = (
        f"{SYNC} --group docs && uv run --no-sync ruff format --check . && "
        "uv run --no-sync ruff check . && uv run --no-sync mypy && "
        "uv run --no-sync sphinx-build -q -n -W --keep-going docs docs/_build/html && "
        f"uv run --no-sync python tools/doc_check.py --git {_quote(str(ROOT))} --ref {ctx.rev}"
    )
    return ctx.sh(check, script, t, _env(t))


def golden(ctx: Context, check: Check) -> int:
    t = ctx.tree(check.name)
    (t / "bench" / "data").symlink_to(_bench_data())
    return ctx.sh(check, f"{SYNC} && uv run --no-sync python bench/golden.py", t, _env(t))


def xlformat_newest(ctx: Context, check: Check) -> int:
    t = ctx.tree(check.name)
    script = (
        "uv lock -q --upgrade-package xlformat && uv sync -q --locked --group dev && "
        "uv run --no-sync python -c "
        "'import xlformat; print(\"xlformat\", xlformat.__version__)' && "
        "uv run --no-sync pytest -q -p no:randomly"
    )
    return ctx.sh(check, script, t, _env(t))


def linux(version: str) -> Callable[[Context, Check], int]:
    def run(ctx: Context, check: Check) -> int:
        root = Path(ctx.args.linux_root).resolve()
        t = ctx.tree(check.name, root)
        name = f"xlrecalc-check-{ctx.rev[:7]}-{version}".replace(".", "")
        docker = ctx.args.docker
        inner = (
            "apt-get update -qq >/dev/null && apt-get install -y -qq procps >/dev/null 2>&1 && "
            "pip install -q uv 2>/dev/null && cp -r /src /tmp/w && cd /tmp/w && "
            f"uv sync -q --python {version} --locked --group dev && "
            f"uv run -q --python {version} python -c 'import sys, platform; "
            'print("interpreter:", sys.version.split()[0], platform.machine())\' && '
            f"uv run -q --python {version} pytest -q -p no:randomly -p no:cacheprovider "
            "-o faulthandler_timeout=300"
        )
        script = (
            f"{docker} rm -f {name} >/dev/null 2>&1; {docker} run --rm --init --name {name} "
            f"--platform {ctx.args.linux_platform} -v {_quote(f'{t}:/src:ro')} "
            "-e UV_PROJECT_ENVIRONMENT=/tmp/venv "
            f"-e UV_CACHE_DIR=/tmp/uvc python:{version}-slim bash -c {_quote(inner)}"
        )
        with _linux_lock(ctx, check):
            code = ctx.sh(check, script, t, cap=ctx.args.linux_cap)
        if code == 124:
            subprocess.run([docker, "kill", name], capture_output=True, check=False)
        return code

    return run


_LINUX = threading.Lock()
_linux_holders = 0


class _linux_lock:  # noqa: N801 (a context manager named for what it holds)
    """``--linux-lock``, held from the first Linux run's start to the last one's end."""

    def __init__(self, ctx: Context, check: Check) -> None:
        self.path = Path(ctx.args.linux_lock).expanduser() if ctx.args.linux_lock else None
        self.check, self.rev = check, ctx.rev

    def __enter__(self) -> None:
        global _linux_holders
        if self.path is None:
            return
        with _LINUX:
            if _linux_holders == 0:
                self._take()
            _linux_holders += 1

    def _take(self) -> None:
        assert self.path is not None
        with self.check.log.open("a", encoding="utf-8") as log:
            while True:
                try:
                    self.path.mkdir()
                    break
                except FileExistsError:
                    owner = self.path / "owner"
                    held = owner.read_text(encoding="utf-8").strip() if owner.exists() else "?"
                    log.write(f"waiting for the Linux lock, held by: {held}\n")
                    log.flush()
                    time.sleep(30)
        (self.path / "owner").write_text(
            f"{os.getpid()} xlrecalc {self.rev[:7]} linux {time.ctime()}\n", encoding="utf-8"
        )

    def __exit__(self, *_: object) -> None:
        global _linux_holders
        if self.path is None:
            return
        with _LINUX:
            _linux_holders -= 1
            if _linux_holders == 0:
                shutil.rmtree(self.path, ignore_errors=True)


def corpus(
    directories: list[str], jobs: int, baseline: str | None, snapshot: str | None
) -> Callable[[Context, Check], int]:
    """A sweep of ``--corpus-rev``'s engine over a set, by ``--rev``'s corpus_compare.py."""

    def run(ctx: Context, check: Check) -> int:
        t = ctx.tree(check.name, archive=_archive(ctx.corpus_rev))
        tool = ctx.tree(f"{check.name}-tool") / "tools" / "corpus_compare.py"  # one a sweep
        shutil.copy(tool, t / "tools" / "corpus_compare.py")
        dirs = " ".join(_quote(str(Path(d).resolve())) for d in directories)
        extra = ""
        if baseline:
            extra += f" --baseline {_quote(str(Path(baseline).resolve()))}"
        if snapshot:
            extra += f" --snapshot {_quote(str(Path(snapshot).resolve()))}"
        script = (
            f"{SYNC} && uv run --no-sync python tools/corpus_compare.py {dirs} "
            f"--out ../{check.name}-out --jobs {jobs} --limit 600{extra} | tail -3"
        )
        return ctx.sh(check, script, t, _env(t))

    return run


def scan(command: str) -> Callable[[Context, Check], int]:
    def run(ctx: Context, check: Check) -> int:
        return ctx.sh(check, command, ROOT)

    return run


def consumer(path: str) -> Callable[[Context, Check], int]:
    def run(ctx: Context, check: Check) -> int:
        assert ctx.wheel is not None
        folder = ctx.out / f"tree-{check.name}"
        folder.mkdir()
        directory, _, ref = path.partition("@")
        source = Path(directory).resolve()
        archive = subprocess.run(
            ["git", "archive", ref or "HEAD"], cwd=source, capture_output=True, check=True
        )
        with tarfile.open(fileobj=io.BytesIO(archive.stdout)) as tar:
            tar.extractall(folder, filter="data")
        _use_wheel(folder / "pyproject.toml", ctx.wheel)
        script = (
            "uv lock -q && uv sync -q --locked --all-extras --group dev && "
            'uv run --no-sync python -c \'import xlrecalc; print("xlrecalc", xlrecalc.__version__, '
            "xlrecalc.__file__)' && uv run --no-sync pytest -q -p no:randomly -p no:cacheprovider"
        )
        return ctx.sh(check, script, folder, _env(folder))

    return run


def _use_wheel(pyproject: Path, wheel: Path) -> None:
    """Point a consumer's ``xlrecalc`` at the wheel, replacing a source it already names.

    The path is relative to the consumer's copy, so that no file of the copy names a folder of
    this machine (a consumer's tests may look for one).
    """
    lines = pyproject.read_text(encoding="utf-8").splitlines()
    relative = Path(os.path.relpath(wheel, pyproject.parent)).as_posix()
    entry = f'xlrecalc = {{ path = "{relative}" }}'
    lines = [line for line in lines if not line.startswith("xlrecalc = ")]
    if "[tool.uv.sources]" in lines:
        lines.insert(lines.index("[tool.uv.sources]") + 1, entry)
    else:
        lines += ["", "[tool.uv.sources]", entry]
    pyproject.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _bench_data() -> Path:
    """This tree's ``bench/data``: the workbooks ``bench/gen.py`` writes, which no commit holds."""
    return ROOT / "bench" / "data"


def _quote(text: str) -> str:
    return "'" + text.replace("'", "'\"'\"'") + "'"


def benchmark(ctx: Context) -> list[dict[str, object]]:
    """Rounds of the README's benchmark, alone: the previous release and the candidate alternating.

    One JSON line per run, each file kept, each row labeled with its side and its commit.
    """
    data = _bench_data()
    if not (data / "bench_1000000.xlsx").exists():
        raise SystemExit("bench/data has no 1,000,000-row workbook: run bench/gen.py first")
    check = Check("bench", lambda c: 0, ctx.out / "bench.log")
    sides: list[tuple[str, str, Path]] = []
    if ctx.args.previous:
        tag = f"v{ctx.args.previous}"
        sides.append(("previous", _rev(tag), ctx.tree("bench-previous", archive=_archive(tag))))
    sides.append(("candidate", ctx.rev, ctx.tree("bench")))
    for _, _, t in sides:
        (t / "bench" / "data").symlink_to(data)
        if ctx.sh(check, SYNC, t, _env(t)):
            raise SystemExit(f"the benchmark's environment did not sync: {check.log}")
    results = []
    for k in range(ctx.args.bench_rounds):
        for label, rev, t in sides:
            written = ctx.out / f"bench-{label}-{k}"
            written.mkdir()
            for bench, command in (
                ("recalc", f"bench/recalc_bench.py 1000000 {_quote(str(written))}"),
                ("engine", "bench/engine_bench.py 1000000 --xlsx"),
            ):
                out = ctx.out / f"bench-{label}-{bench}-{k}.json"
                if ctx.sh(check, f".venv/bin/python {command} > {_quote(str(out))}", t, _env(t)):
                    raise SystemExit(f"the benchmark failed: {check.log}")
                row = json.loads(out.read_text(encoding="utf-8").strip().splitlines()[-1])
                if "file" in row:
                    row["file"] = Path(str(row["file"])).name
                results.append({"bench": bench, "round": k + 1, "label": label, "rev": rev, **row})
            shutil.rmtree(written)
    with (ctx.out / "bench.jsonl").open("w", encoding="utf-8") as f:
        f.writelines(json.dumps(r) + "\n" for r in results)
    return results


def _bench_line(rows: list[dict[str, object]], label: str, rounds: int) -> str:
    """The best of the rounds of one side: the recalculation's time and peak, the change of A1."""
    mine = [r for r in rows if r["label"] == label]
    recalc = min((r for r in mine if r["bench"] == "recalc"), key=lambda r: r["total_s"])  # type: ignore[arg-type, return-value]
    engine = min((r for r in mine if r["bench"] == "engine"), key=lambda r: r["reeval_A1_s"])  # type: ignore[arg-type, return-value]
    peaks = sorted(r["peak_mb"] for r in mine if r["bench"] == "recalc")  # type: ignore[type-var]
    return (
        f"{label} {str(recalc['rev'])[:7]}, best of {rounds}: recalculate {recalc['total_s']} s, "
        f"peak {recalc['peak_mb']} MB (all rounds {', '.join(map(str, peaks))}); "
        f"change A1 {engine['reeval_A1_s']:.2f} s"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--out", required=True)
    parser.add_argument("--rev", default="HEAD")
    parser.add_argument("--previous", help="the last release, as its tag's version (0.17.0)")
    parser.add_argument("--bench-rounds", type=int, default=3)
    parser.add_argument("--bench-only", action="store_true", help="the benchmark alone, then stop")
    parser.add_argument("--skip-bench", action="store_true", help="start after the benchmark")
    parser.add_argument("--linux", nargs="*", default=["3.11", "3.14"])
    parser.add_argument("--linux-root", help="a folder the container runtime can mount")
    parser.add_argument("--linux-platform", default="linux/arm64")
    parser.add_argument("--linux-cap", type=int, default=1200, help="seconds per Linux run")
    parser.add_argument("--linux-lock", help="a directory to hold as a lock while Linux runs")
    parser.add_argument("--docker", default="docker")
    parser.add_argument("--corpus", nargs="*", default=[])
    parser.add_argument("--corpus-jobs", type=int, default=6)
    parser.add_argument("--corpus-rev", help="the engine the sweep runs (default: --rev)")
    parser.add_argument("--modern", nargs="*", default=[], help="a second set, its own baseline")
    parser.add_argument("--modern-jobs", type=int, default=4)
    parser.add_argument("--modern-baseline")
    parser.add_argument("--modern-snapshot")
    parser.add_argument("--baseline")
    parser.add_argument("--snapshot")
    parser.add_argument("--consumer", nargs="*", default=[], help="DIR or DIR@REF")
    parser.add_argument(
        "--scan", action="append", default=[], metavar="COMMAND", help="a command run as a check"
    )
    parser.add_argument("--cap", type=int, default=5400, help="seconds per check")
    args = parser.parse_args()
    if args.linux and not args.linux_root:
        parser.error("--linux needs --linux-root (or --linux with no versions to skip it)")
    ctx = Context(args)
    ctx.out.mkdir(parents=True, exist_ok=False)
    start = time.monotonic()
    summary = [f"release checks of {ctx.rev}"]
    if args.bench_rounds and not args.skip_bench:
        rows = benchmark(ctx)
        summary.append(f"bench: {time.monotonic() - start:.0f} s, ended {time.ctime()}")
        summary += [
            "bench " + _bench_line(rows, label, args.bench_rounds)
            for label in ("previous", "candidate")
            if any(r["label"] == label for r in rows)
        ]
        if args.bench_only:
            (ctx.out / "summary.txt").write_text("\n".join(summary) + "\n", encoding="utf-8")
            print("\n".join(summary))
            return 0
    dist = ctx.out / "dist"
    tree = ctx.tree("wheel")
    if subprocess.run(
        ["uv", "build", "-q", "--wheel", "-o", str(dist)], cwd=tree, check=False
    ).returncode:
        raise SystemExit("the wheel did not build")
    ctx.wheel = next(dist.glob("*.whl"))
    runs: dict[str, Callable[[Context, Check], int]] = {
        "slow": slow,
        "build": build,
        "docs": docs,
        "golden": golden,
        "xlformat-newest": xlformat_newest,
        **{f"linux-{v}": linux(v) for v in args.linux},
        **(
            {"corpus": corpus(args.corpus, args.corpus_jobs, args.baseline, args.snapshot)}
            if args.corpus
            else {}
        ),
        **(
            {
                "corpus-modern": corpus(
                    args.modern, args.modern_jobs, args.modern_baseline, args.modern_snapshot
                )
            }
            if args.modern
            else {}
        ),
        **{
            f"consumer-{Path(p.partition('@')[0]).resolve().name}": consumer(p)
            for p in args.consumer
        },
        **{f"scan-{n}": scan(command) for n, command in enumerate(args.scan, 1)},
    }
    checks = [
        Check(name, lambda c, f=f: f(ctx, c), ctx.out / f"{name}.log") for name, f in runs.items()
    ]
    parallel = time.monotonic()

    def go(check: Check) -> None:
        began = time.monotonic()
        try:
            check.code = check.run(check)
        except BaseException as e:  # a check that cannot run is reported, not raised
            check.code = 1
            with check.log.open("a", encoding="utf-8") as log:
                log.write(f"could not run: {e!r}\n")
        check.seconds = time.monotonic() - began

    threads = [threading.Thread(target=go, args=(c,)) for c in checks]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    for c in checks:
        text = (
            c.log.read_text(encoding="utf-8", errors="replace").splitlines()
            if c.log.exists()
            else []
        )
        tail = [line for line in text if line.strip()][-2:]
        result = "passed" if c.code == 0 else f"FAILED ({c.code})"
        summary.append(f"{c.name}: {result} in {c.seconds:.0f} s | " + " | ".join(tail))
    summary.append(
        f"parallel checks: {time.monotonic() - parallel:.0f} s; "
        f"in all: {time.monotonic() - start:.0f} s"
    )
    (ctx.out / "summary.txt").write_text("\n".join(summary) + "\n", encoding="utf-8")
    print("\n".join(summary))
    return 0 if all(c.code == 0 for c in checks) else 1


if __name__ == "__main__":
    sys.exit(main())
