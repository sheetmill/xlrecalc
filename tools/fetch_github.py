"""Fetch openly licensed workbooks from public GitHub repositories, slowly, for a local corpus.

    uv run python tools/fetch_github.py fetch --out DIR   # a folder outside the repository
    uv run python tools/fetch_github.py count DIR     # files using structured references

Repositories are found by repository search (a license qualifier with spreadsheet words), only
those whose detected license is one of ``LICENSES``; each is listed once at its default branch's
commit, and its ``.xlsx`` files (never ``.xlsm``) are downloaded at that commit through the contents
API. Requests go through ``gh`` as authenticated, one at a time: a search at most every 10 s, a
listing or download at most every 2 s. The run stops at once, without retrying, on a 403 or 429,
a ``retry-after`` header, ``x-ratelimit-remaining: 0``, a secondary rate limit, or three errors in
a row, and records where. Caps: 300 repositories, 3,000 files, 20 MB a file, 5 GB in all. After
500 files it counts those using structured references in a cell formula (``count``, run under the
memory watchdog) and stops when fewer than 5 do.

Files are stored by their SHA-256 under ``--out``, outside every repository, with
``manifest.jsonl`` (repository, license, commit, path, size, SHA-256) and ``stopped.json``. Nothing
fetched is ever committed. The files are third-party data: read only by this repository's tools
(``count`` with the standard library's ``zipfile``), never opened in Excel (CAPTURING.md §4).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import time
import zipfile
from collections.abc import Iterator
from pathlib import Path
from typing import Any
from urllib.parse import quote

LICENSES = ("mit", "apache-2.0", "bsd-2-clause", "bsd-3-clause", "cc0-1.0", "cc-by-4.0",
            "unlicense", "isc")  # fmt: skip
WORDS = (
    "topic:excel",
    "topic:spreadsheet",
    "topic:xlsx",
    '"financial model"',
    '"budget template"',
    "excel template",
    "spreadsheet template",
    "excel workbook",
)
SEARCH_GAP, FETCH_GAP = 10.0, 2.0
MAX_REPOS, MAX_FILES = 300, 3000
MAX_FILE, MAX_TOTAL = 20 * 1024 * 1024, 5 * 1024**3
CHECK_AFTER, MIN_STRUCTURED = 500, 5


class StopError(Exception):
    """A condition that ends the run (a rate limit, three errors in a row, a cap)."""


class Client:
    """``gh api``, one request at a time, spaced, stopping on any sign of a limit."""

    def __init__(self) -> None:
        self.last = {"search": 0.0, "fetch": 0.0}
        self.errors = 0
        self.requests = 0

    def get(self, path: str, kind: str, raw: bool = False) -> bytes:
        gap = SEARCH_GAP if kind == "search" else FETCH_GAP
        wait = self.last[kind] + gap - time.monotonic()
        other = "fetch" if kind == "search" else "search"
        wait = max(wait, self.last[other] + FETCH_GAP - time.monotonic())
        if wait > 0:
            time.sleep(wait)
        args = ["gh", "api", "-i", path]
        if raw:
            args[3:3] = ["-H", "Accept: application/vnd.github.raw"]
        done = subprocess.run(args, capture_output=True, timeout=300)
        self.last[kind] = time.monotonic()
        self.requests += 1
        head, _, body = done.stdout.partition(b"\r\n\r\n")
        if not body and b"\n\n" in done.stdout:
            head, _, body = done.stdout.partition(b"\n\n")
        text = head.decode("latin-1").lower()
        status = re.match(r"http/\S+ (\d+)", text)
        code = int(status.group(1)) if status else 0
        limited = (
            code in (403, 429)
            or re.search(r"^retry-after:", text, re.M) is not None
            or re.search(r"x-ratelimit-remaining:\s*0\b", text) is not None
            or b"secondary rate limit" in done.stdout.lower()
            or b"secondary rate limit" in done.stderr.lower()
        )
        if limited:
            raise StopError(f"rate limit at {path} (status {code})")
        if done.returncode != 0 or code >= 400 or code == 0:
            self.errors += 1
            if self.errors >= 3:
                raise StopError(f"three errors in a row, the last at {path} (status {code})")
            raise LookupError(f"{path}: status {code}")
        self.errors = 0
        return body


def _repositories(client: Client, seen: set[str]) -> Iterator[tuple[dict[str, Any], str]]:
    """Repositories found by search, each once, with an allowed license."""
    for license_ in LICENSES:
        for words in WORDS:
            query = quote(f"{words} license:{license_}")
            try:
                found = json.loads(
                    client.get(f"search/repositories?q={query}&per_page=50", "search")
                )
            except LookupError:
                continue
            for repo in found.get("items", []):
                key = (repo.get("license") or {}).get("key")
                if key in LICENSES and repo["full_name"] not in seen:
                    seen.add(repo["full_name"])
                    yield repo, key


def fetch(out: Path) -> dict[str, object]:
    out.mkdir(parents=True, exist_ok=True)
    manifest = out / "manifest.jsonl"
    have = {json.loads(line)["sha256"] for line in manifest.read_text().splitlines()} \
        if manifest.exists() else set()  # fmt: skip
    client = Client()
    seen: set[str] = set()
    repos = files = total = 0
    checked = False
    state: dict[str, object] = {}
    try:
        for repo, license_ in _repositories(client, seen):
            if repos >= MAX_REPOS:
                raise StopError("repository cap")
            repos += 1
            name, branch = repo["full_name"], repo["default_branch"]
            try:
                head = json.loads(client.get(f"repos/{name}/branches/{quote(branch)}", "fetch"))
                sha = head["commit"]["sha"]
                tree = json.loads(client.get(f"repos/{name}/git/trees/{sha}?recursive=1", "fetch"))
            except LookupError:
                continue
            for item in tree.get("tree", []):
                path = item.get("path", "")
                if item.get("type") != "blob" or not re.search(r"\.xlsx$", path, re.I):
                    continue
                size = int(item.get("size") or 0)
                if size > MAX_FILE:
                    continue
                if files >= MAX_FILES or total + size > MAX_TOTAL:
                    raise StopError("file or size cap")
                try:
                    data = client.get(
                        f"repos/{name}/contents/{quote(path)}?ref={sha}", "fetch", raw=True
                    )
                except LookupError:
                    continue
                digest = hashlib.sha256(data).hexdigest()
                if digest in have:
                    continue
                have.add(digest)
                suffix = path.rsplit(".", 1)[1].lower()
                (out / f"{digest}.{suffix}").write_bytes(data)
                record = {"repository": name, "license": license_, "commit": sha, "path": path,
                          "size": len(data), "sha256": digest}  # fmt: skip
                with manifest.open("a") as f:
                    f.write(json.dumps(record) + "\n")
                files += 1
                total += len(data)
                if files >= CHECK_AFTER and not checked:
                    checked = True
                    using = _count_watched(out)
                    state["structured_after_500"] = using
                    if using < MIN_STRUCTURED:
                        raise StopError(
                            f"{using} of the first {files} files use structured references"
                        )
        state["stopped"] = "searches exhausted"
    except StopError as stop:
        state["stopped"] = str(stop)
    state.update(repositories=repos, files=files, bytes=total, requests=client.requests)
    (out / "stopped.json").write_text(json.dumps(state, indent=1) + "\n")
    return state


def _count_watched(folder: Path) -> int:
    """``count`` in a child under the 4 GB memory watchdog."""
    done = subprocess.run(
        [sys.executable, "-m", "tests.watchdog", "--", sys.executable,
         str(Path(__file__).resolve()), "count", str(folder)],
        capture_output=True, text=True, timeout=3600, cwd=Path(__file__).resolve().parents[1],
    )  # fmt: skip
    m = re.search(r"^using (\d+)", done.stdout, re.M)
    return int(m.group(1)) if m else 0


def count(folder: Path) -> tuple[int, int, int]:
    """Files read, files holding tables, files with a structured reference in a cell formula."""
    from xlrecalc._grammar._tokens import Kind, tokenize

    read = tables = using = 0
    for path in sorted(folder.glob("*.xlsx")):
        try:
            z = zipfile.ZipFile(path)
            names = z.namelist()
        except (zipfile.BadZipFile, OSError):
            continue
        read += 1
        if not any(n.startswith("xl/tables/") for n in names):
            continue
        tables += 1
        found = False
        for n in names:
            if found or not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n):
                continue
            if z.getinfo(n).file_size > 200 * 1024 * 1024:
                continue
            for text in re.findall(rb"<f\b[^>]*>([^<]*)</f>", z.read(n)):
                try:
                    toks = tokenize(text.decode("utf-8", "replace").replace("&amp;", "&"))
                except Exception:
                    continue
                if any(t.kind is Kind.STRUCTURED for t in toks):
                    found = True
                    break
        using += found
    return read, tables, using


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        prog="tools/fetch_github.py",
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    actions = parser.add_subparsers(dest="action", required=True)
    f = actions.add_parser("fetch", help="fetch, under the limits above")
    f.add_argument("--out", type=Path, required=True)
    c = actions.add_parser("count", help="count files using structured references")
    c.add_argument("folder", type=Path)
    args = parser.parse_args(argv)
    if args.action == "fetch":
        print(json.dumps(fetch(args.out), indent=1))
    else:
        read, tables, using = count(args.folder)
        print(f"read {read}\ntables {tables}\nusing {using}")


if __name__ == "__main__":
    main()
