"""Audit exactly the objects introduced by the pre-push ref updates on stdin."""

from __future__ import annotations

import os
import re
import subprocess
import sys
from pathlib import Path


def git(*args: str, data: bytes | None = None) -> bytes:
    # Never echo Git diagnostics or command arguments. They may include the
    # remote URL, a matched filename, or other private material.
    return subprocess.run(
        ["git", "--no-replace-objects", *args], input=data, capture_output=True, check=True,
    ).stdout


def policy() -> tuple[list[re.Pattern], list[re.Pattern], set[str]]:
    roots = [Path.home(), Path.cwd().parent]
    if os.environ.get("USERPROFILE"):
        roots.insert(0, Path(os.environ["USERPROFILE"]))
    for root in roots:
        source = root / "agent-memory/bin/audit-agent-memory.ps1"
        if source.is_file():
            break
    else:
        raise ValueError("canonical audit policy is unavailable")
    source_text = source.read_text(encoding="utf-8-sig")

    def entries(name: str) -> list[str]:
        match = re.search(rf"(?m)^\s*\${name}\s*=\s*@\(\s*\n([\s\S]*?)^\s*\)", source_text)
        if not match:
            raise ValueError("missing canonical audit list " + name)
        values = []
        for line in match[1].splitlines():
            if not line.strip() or line.lstrip().startswith("#"):
                continue
            literal = re.fullmatch(r"\s*'((?:[^']|'')*)'\s*,?\s*(?:#.*)?", line)
            if not literal:
                raise ValueError("unsupported entry in canonical audit list " + name)
            values.append(literal[1].replace("''", "'"))
        return values

    files = [re.compile(p, re.I) for p in entries("ForbiddenPatterns")]
    messages = [re.compile(p, re.I | re.M) for p in entries("ForbiddenCommitMessagePatterns")]
    if not files or not messages:
        raise ValueError("empty canonical audit rules")
    return files, messages, set(entries("AllowedFiles"))


def audit(destination: str) -> None:
    tips: set[str] = set()
    old: set[str] = set()
    for line in sys.stdin.buffer:
        _, tip, _, previous = line.split()
        if not all(re.fullmatch(rb"[0-9a-f]{40}|[0-9a-f]{64}", oid) for oid in (tip, previous)):
            raise ValueError("invalid Git ref update")
        if previous.strip(b"0"):
            old.add(previous.decode())
        if tip.strip(b"0"):
            tips.add(tip.decode())
    if not tips:
        return

    files, messages, allowed = policy()
    # New refs have no old tip; existing refs can merge history from other
    # already-published branches. Tracking refs can be stale in either case.
    advertised = git("ls-remote", "--refs", "--", destination)
    old.update(row.split(b"\t")[0].decode() for row in advertised.splitlines())

    def check(raw: bytes, patterns: list[re.Pattern], oid: str, kind: str) -> None:
        text = raw.decode("utf-8", "surrogateescape")
        if any(pattern.search(text) for pattern in patterns):
            raise ValueError(f"restricted {kind} in Git object {oid}")

    seen_blobs: set[str] = set()

    def blob(oid: str) -> None:
        if oid in seen_blobs:
            return
        seen_blobs.add(oid)
        raw = git("cat-file", "blob", oid)
        if b"\0" not in raw[:8000]:  # Same binary policy as the canonical audit.
            check(raw, files, oid, "file content")

    def tree_entries(oid: str) -> None:
        for record in git("ls-tree", "-r", "-z", oid).split(b"\0"):
            if record:
                meta, path = record.split(b"\t", 1)
                _, kind, sha = meta.split()
                if kind == b"blob" and os.fsdecode(path) not in allowed:
                    blob(sha.decode())

    commits = set()
    for tip in tips:
        oid = tip
        kind = git("cat-file", "-t", oid).strip()
        while kind == b"tag" and oid not in old:
            tag = git("cat-file", "tag", oid)
            head, body = tag.split(b"\n\n", 1)
            check(body, files + messages, oid, "tag message")
            oid = head.splitlines()[0].removeprefix(b"object ").decode()
            kind = git("cat-file", "-t", oid).strip()
        # A published ancestor can still carry a prohibited file onto a new
        # branch tip. Preserve the full-file check on each proposed snapshot.
        if kind == b"commit":
            tree_entries(oid)
            if oid not in old:
                commits.add(oid)
        elif oid in old:
            continue
        elif kind == b"tree":
            tree_entries(oid)
        elif kind == b"blob":
            blob(oid)
        else:
            raise ValueError("unknown Git object type")

    if not commits:
        return
    # Old tips missing from the local object database cannot be exclusions.
    # Omitting them audits more history. Non-commit tags have no commit history.
    revisions = sorted(commits)
    if old:
        requests = "".join(f"{oid}^{{commit}}\n" for oid in sorted(old)).encode()
        for row in git("cat-file", "--batch-check=%(objectname) %(objecttype)", data=requests).splitlines():
            sha, kind = row.split()
            if kind == b"commit":
                revisions.append("^" + sha.decode())

    for rev in git("rev-list", "--stdin", data=("\n".join(revisions) + "\n").encode()).splitlines():
        oid = rev.decode()
        check(git("cat-file", "commit", oid).partition(b"\n\n")[2], files + messages, oid, "commit message")
        # Combined diffs include paths changed against every parent. Content
        # inherited at the same path was checked in the commit that added it.
        records = git("diff-tree", "--root", "-c", "-r", "--raw", "--no-abbrev", "--no-renames",
                      "--no-commit-id", "-z", oid).split(b"\0")
        for meta, path in zip(records[::2], records[1::2]):
            # One colon and source mode per parent, followed by the result
            # mode, the source object IDs, the result object ID and status.
            parents = len(meta) - len(meta.lstrip(b":"))
            fields = meta.split()
            mode, sha = fields[parents], fields[-2]
            if mode not in (b"000000", b"160000") and os.fsdecode(path) not in allowed:
                blob(sha.decode())


if __name__ == "__main__":
    try:
        audit(sys.argv[2])
    except subprocess.CalledProcessError:
        sys.exit("[pre-push] Git could not enumerate the outgoing objects. Push blocked.")
    except (OSError, re.error, UnicodeError):
        sys.exit("[pre-push] Could not read the public-safe policy or Git objects. Push blocked.")
    except ValueError as exc:
        sys.exit(f"[pre-push] {exc}. Push blocked.")
    print("[pre-push] OK - outgoing objects passed the public-safe audit.")
