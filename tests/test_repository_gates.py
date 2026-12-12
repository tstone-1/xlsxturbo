"""Regression checks for the public push and workflow action gates."""

from __future__ import annotations

import runpy
import subprocess
from pathlib import Path
from unittest.mock import patch

import pytest

from tests.helpers import REPO_ROOT, repo_checkout_available

pytestmark = pytest.mark.skipif(not repo_checkout_available(), reason="needs the source checkout's gates")
ZERO = "0" * 40
FILE_MARKER = "example-blocked-file-text"
MESSAGE_MARKER = "example-blocked-message-text"


@pytest.fixture
def history(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> tuple[Path, Path, str]:
    """A synthetic published branch and an isolated hook policy."""
    repo = tmp_path / "work"
    repo.mkdir()
    home = tmp_path / "home"
    monkeypatch.setenv("HOME", str(home))
    monkeypatch.setenv("USERPROFILE", str(home))
    monkeypatch.setenv("GIT_CONFIG_NOSYSTEM", "1")
    monkeypatch.setenv("GIT_CONFIG_GLOBAL", str(tmp_path / "no-config"))
    monkeypatch.delenv("SKIP_AGENT_MEMORY_AUDIT", raising=False)
    policy = home / "agent-memory/bin/audit-agent-memory.ps1"
    policy.parent.mkdir(parents=True)
    policy.write_text(
        f"$ForbiddenPatterns = @(\n'{FILE_MARKER}'\n)\n"
        f"$ForbiddenCommitMessagePatterns = @(\n'{MESSAGE_MARKER}'\n)\n"
        "$AllowedFiles = @(\n'allowed.txt'\n)\n",
        encoding="utf-8",
    )
    git(repo, "init", "-b", "main")
    git(repo, "config", "user.name", "Example")
    git(repo, "config", "user.email", "example@example.invalid")
    git(repo, "commit", "--allow-empty", "-m", "Published baseline")
    remote = tmp_path / "remote.git"
    git(repo, "clone", "--bare", ".", str(remote))
    return repo, remote, git(repo, "rev-parse", "HEAD")


def git(repo: Path, *args: str) -> str:
    """Run Git exclusively in the temporary fixture."""
    return subprocess.run(  # noqa: S603 - fixed Git commands in the synthetic history
        ["git", *args], cwd=repo, capture_output=True, text=True, check=True,  # noqa: S607
    ).stdout.strip()


def audit(repo: Path, remote: Path, *updates: tuple[str, str, str]) -> subprocess.CompletedProcess[str]:
    """Feed the pre-push program the same ref records that Git supplies."""
    records = "".join(f"{name} {tip} {name} {old}\n" for name, tip, old in updates)
    refs = repo.parent / "ref-updates"
    refs.write_text(records, encoding="utf-8")
    return subprocess.run(  # noqa: S603 - Git runs the actual hook against synthetic commits
        ["git", "-c", f"core.hooksPath={REPO_ROOT / '.githooks'}", "hook", "run",  # noqa: S607
         f"--to-stdin={refs}", "pre-push", "--", "origin", str(remote)],
        cwd=repo, text=True, capture_output=True, check=False,
    )


@pytest.mark.parametrize("new_branch", [False, True])
def test_push_checks_an_earlier_commit_with_a_clean_tip(
    history: tuple[Path, Path, str], new_branch: bool,
) -> None:
    """A later cleanup cannot remove a prohibited blob from the outgoing history."""
    repo, remote, base = history
    path = repo / "data.txt"
    path.write_text(FILE_MARKER, encoding="utf-8")
    git(repo, "add", "data.txt")
    git(repo, "commit", "-m", "First change")
    path.write_text("ordinary text", encoding="utf-8")
    git(repo, "commit", "-am", "Second change")
    tip = git(repo, "rev-parse", "HEAD")
    result = audit(repo, remote, ("refs/heads/topic", tip, ZERO if new_branch else base))
    assert result.returncode == 1
    assert "restricted file content" in result.stderr
    assert FILE_MARKER not in result.stderr + result.stdout


def test_push_distinguishes_tag_messages_commits_and_deletions(history: tuple[Path, Path, str]) -> None:
    """An unrelated branch and a deletion cannot affect a clean tag's verdict."""
    repo, remote, base = history
    git(repo, "commit", "--allow-empty", "-m", MESSAGE_MARKER)
    commit = git(repo, "rev-parse", "HEAD")
    git(repo, "tag", "-a", "ordinary", base, "-m", "Version one")
    clean = git(repo, "rev-parse", "ordinary")
    git(repo, "tag", "-a", "flagged", base, "-m", MESSAGE_MARKER)
    flagged = git(repo, "rev-parse", "flagged")
    assert audit(repo, remote, ("refs/tags/ordinary", clean, ZERO), ("refs/heads/old", ZERO, base)).returncode == 0
    assert audit(repo, remote, ("refs/heads/old", ZERO, base)).returncode == 0
    for name, oid, message in [("refs/heads/topic", commit, "commit"), ("refs/tags/flagged", flagged, "tag")]:
        result = audit(repo, remote, (name, oid, ZERO))
        assert result.returncode == 1
        assert f"restricted {message} message" in result.stderr
        assert MESSAGE_MARKER not in result.stderr + result.stdout


def test_push_scans_committed_paths_and_honours_the_policy_exclusion(history: tuple[Path, Path, str]) -> None:
    """Excluding one path does not exempt the same blob under another path."""
    repo, remote, base = history
    (repo / "allowed.txt").write_text(FILE_MARKER, encoding="utf-8")
    (repo / "binary.dat").write_bytes(b"\0" + FILE_MARKER.encode())
    git(repo, "add", "allowed.txt", "binary.dat")
    git(repo, "commit", "-m", "Allowed inputs")
    assert audit(repo, remote, ("refs/heads/topic", git(repo, "rev-parse", "HEAD"), base)).returncode == 0
    git(repo, "mv", "allowed.txt", "other.txt")
    git(repo, "commit", "-m", "Renamed input")
    (repo / "other.txt").write_text("clean uncommitted content", encoding="utf-8")
    result = audit(repo, remote, ("refs/heads/topic", git(repo, "rev-parse", "HEAD"), base))
    assert result.returncode == 1
    assert "restricted file content" in result.stderr


def test_merging_a_published_topic_only_checks_new_objects(history: tuple[Path, Path, str]) -> None:
    """A previously published message is exempt, while a new bad message fails."""
    repo, remote, base = history
    git(repo, "switch", "-c", "topic")
    (repo / "topic.txt").write_text("published", encoding="utf-8")
    git(repo, "add", "topic.txt")
    git(repo, "commit", "-m", MESSAGE_MARKER)
    git(remote, "fetch", str(repo), "refs/heads/topic:refs/heads/topic")
    git(repo, "switch", "main")
    git(repo, "merge", "--no-ff", "topic", "-m", "Merge published topic")
    merge = git(repo, "rev-parse", "HEAD")
    result = audit(repo, remote, ("refs/heads/main", merge, base))
    assert result.returncode == 0, result.stderr
    git(repo, "commit", "--allow-empty", "-m", MESSAGE_MARKER)
    outgoing = git(repo, "rev-parse", "HEAD")
    result = audit(repo, remote, ("refs/heads/main", outgoing, base))
    assert result.returncode == 1
    assert f"restricted commit message in Git object {outgoing}" in result.stderr


def test_new_tip_checks_files_inherited_from_a_published_branch(history: tuple[Path, Path, str]) -> None:
    """The full snapshot check still applies to files inherited from published history."""
    repo, remote, base = history
    (repo / "data.txt").write_text(FILE_MARKER, encoding="utf-8")
    git(repo, "add", "data.txt")
    git(repo, "commit", "-m", "Published topic")
    git(remote, "fetch", str(repo), "HEAD:refs/heads/topic")
    git(repo, "commit", "--allow-empty", "-m", "New change")
    result = audit(repo, remote, ("refs/heads/main", git(repo, "rev-parse", "HEAD"), base))
    assert result.returncode == 1
    assert "restricted file content" in result.stderr


def test_a_merge_only_file_change_is_checked(history: tuple[Path, Path, str]) -> None:
    """The merge tree can introduce a version present in neither parent."""
    repo, remote, base = history
    git(repo, "switch", "-c", "topic")
    (repo / "report.txt").write_text("ordinary", encoding="utf-8")
    git(repo, "add", "report.txt")
    git(repo, "commit", "-m", "Add report")
    git(repo, "switch", "main")
    git(repo, "merge", "--no-ff", "--no-commit", "topic")
    (repo / "report.txt").write_text(FILE_MARKER, encoding="utf-8")
    git(repo, "add", "report.txt")
    git(repo, "commit", "-m", "Resolve report")
    # Keep the prohibited blob only in the merge, outside the tip scan.
    (repo / "report.txt").write_text("ordinary", encoding="utf-8")
    git(repo, "commit", "-am", "Restore report")
    result = audit(repo, remote, ("refs/heads/main", git(repo, "rev-parse", "HEAD"), base))
    assert result.returncode == 1
    assert "restricted file content" in result.stderr


@pytest.mark.parametrize("second", ["example/tool@v1.2.3 # v1.2.3", "example/tool@" + "2" * 40])
def test_one_missing_action_pin_or_label_fails_beside_a_valid_one(tmp_path: Path, second: str) -> None:
    """Both step actions and reusable workflows must carry an individually valid pin."""
    gate = runpy.run_path(str(REPO_ROOT / ".github/scripts/check_action_pins.py"))
    path = tmp_path / "workflow.yaml"
    path.write_text(
        "jobs:\n  build:\n    steps:\n      - uses: example/build@" + "1" * 40 + " # v1.0.0\n"
        "  reuse:\n    uses: " + second + "\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match=r"workflow.yaml:6:"):
        gate["workflow_pins"](path)


def test_action_check_reads_yaml_nodes_and_matches_resolved_versions(tmp_path: Path) -> None:
    """Quoted refs work, script text is ignored, and a wrong resolved SHA fails."""
    gate_path = REPO_ROOT / ".github/scripts/check_action_pins.py"
    fake_path = tmp_path / "scripts/check_action_pins.py"
    workflows = tmp_path / "workflows"
    workflows.mkdir()
    sha = "1" * 40
    (workflows / "build.yml").write_text(
        f"jobs:\n  build:\n    steps:\n      - uses: 'example/build@{sha}' # v1.0.0\n"
        "      - run: |\n          uses: this/is-text@v2\n      - uses: ./local\n",
        encoding="utf-8",
    )
    main = runpy.run_path(str(gate_path))["main"]
    main.__globals__["__file__"] = str(fake_path)
    for resolved, expected in [(sha, 0), ("2" * 40, 1)]:
        with patch("subprocess.run", return_value=subprocess.CompletedProcess([], 0, stdout=resolved)) as command:
            assert main() == expected
            assert command.call_args.args[0] == ["gh", "api", "repos/example/build/commits/v1.0.0", "--jq", ".sha"]
