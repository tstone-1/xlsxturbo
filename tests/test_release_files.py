"""Release artifact checks must fail while publication is still reversible."""

from __future__ import annotations

import json
import runpy
import subprocess
from pathlib import Path
from unittest.mock import patch

import pytest
import yaml

from tests.helpers import REPO_ROOT, repo_checkout_available

pytestmark = pytest.mark.skipif(not repo_checkout_available(), reason="reads the release scripts and workflow")
SCRIPT = ".github/scripts/release_files.py"
# Map the actual release.yml target jobs to Cargo's target triple.
RUST_TARGET = {
    ("linux", "x86_64"): "x86_64-unknown-linux-gnu",
    ("linux", "aarch64"): "aarch64-unknown-linux-gnu",
    ("macos", "x86_64"): "x86_64-apple-darwin",
    ("macos", "aarch64"): "aarch64-apple-darwin",
    ("windows", "x64"): "x86_64-pc-windows-msvc",
}


def release_jobs() -> dict:
    """Read the real workflow, including the target matrix and its upload steps."""
    return yaml.safe_load((REPO_ROOT / ".github/workflows/release.yml").read_text(encoding="utf-8"))["jobs"]


@pytest.mark.parametrize("contents", [None, b"", b"source distribution"])
def test_sdist_requires_nonempty_archive_of_this_version(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, contents: bytes | None,
) -> None:
    """An old archive, a missing archive and a zero-byte archive must never publish."""
    check = runpy.run_path(str(REPO_ROOT / SCRIPT))["check_sdist"]
    monkeypatch.chdir(tmp_path)
    Path("pyproject.toml").write_text('[project]\nversion = "1.2.3"\n', encoding="utf-8")
    Path("dist").mkdir()
    archive = Path("dist/xlsxturbo-1.2.3.tar.gz")
    stale = Path("dist/xlsxturbo-1.2.2.tar.gz")
    stale.write_bytes(b"stale source distribution")
    if contents is not None:
        archive.write_bytes(contents)
    if not contents:
        with pytest.raises(SystemExit, match=r"missing or empty.*1.2.3"):
            check()
    else:
        with pytest.raises(SystemExit, match="expected only"):
            check()
        stale.unlink()
        check()


@pytest.mark.parametrize("windows_output", ["missing", "empty", "complete"])
def test_release_requires_one_nonempty_sbom_per_built_target(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, windows_output: str,
) -> None:
    """Keep the production graph, including edges between two packages that both ship."""
    generate = runpy.run_path(str(REPO_ROOT / SCRIPT))["generate_sboms"]
    jobs = release_jobs()
    expected = {
        RUST_TARGET[name, arch]
        for name, job in jobs.items()
        for arch in job.get("strategy", {}).get("matrix", {}).get("target", ())
    }
    assert expected
    monkeypatch.chdir(tmp_path)
    Path("pyproject.toml").write_text('[tool.maturin]\nfeatures = ["pyo3/extension-module"]\n', encoding="utf-8")
    root, getrandom, libc, cfg_if, rand_core = [  # rand_core is enabled only by a dev-dependency's feature.
        {"name": name, "version": "1.0", "bom-ref": f"id:{name}"}
        for name in ("xlsxturbo", "getrandom", "libc", "cfg-if", "rand_core")
    ]
    extension = {"type": "library", "name": "xlsxturbo_core"}
    inventory = {
        "metadata": {"component": {**root, "components": [extension, {"type": "application", "name": "xlsxturbo"}]}},
        "components": [getrandom, libc, cfg_if, rand_core],
        "dependencies": [
            {"ref": "id:xlsxturbo", "dependsOn": ["id:getrandom", "id:libc"]},
            {"ref": "id:getrandom", "dependsOn": ["id:cfg-if", "id:rand_core", "id:libc"]},
        ],
    }

    def generator(args: list[str], *, check: bool, **kwargs: object) -> subprocess.CompletedProcess[str]:
        assert check
        assert args[args.index("--features") + 1] == "pyo3/extension-module"
        target = args[args.index("--target") + 1]
        assert target in expected
        if args[:2] == ["cargo", "tree"]:
            assert args[args.index("--edges") + 1] == "normal,build"
            assert "--locked" in args
            assert args[args.index("--format") + 1] == "\t{p}"
            tree = "0\txlsxturbo v1.0 (/build)\n1\tgetrandom v1.0\n2\tcfg-if v1.0\n1\tlibc v1.0\n"
            return subprocess.CompletedProcess(args, 0, stdout=tree)
        assert args[:2] == ["cargo", "cyclonedx"]
        assert "--target-in-filename" in args
        assert "--all" in args
        output = windows_output if target == "x86_64-pc-windows-msvc" else "complete"
        if output != "missing":
            data = json.dumps(inventory).encode() if output == "complete" else b""
            Path(f"xlsxturbo_{target}.cdx.json").write_bytes(data)
        return subprocess.CompletedProcess(args, 0)

    with patch.object(subprocess, "run", side_effect=generator):
        if windows_output != "complete":
            with pytest.raises(SystemExit, match=r"missing or empty.*windows-msvc"):
                generate()
        else:
            generate()
            assert {p.name for p in Path("sbom").iterdir()} == {f"xlsxturbo_{t}.cdx.json" for t in expected}
            for path in Path("sbom").iterdir():
                bom = json.loads(path.read_bytes())
                assert bom["metadata"]["component"]["components"] == [extension]
                assert bom["metadata"]["component"]["type"] == "library"
                assert bom["components"] == [getrandom, libc, cfg_if]
                assert {d["ref"]: d["dependsOn"] for d in bom["dependencies"]} == {
                    "id:xlsxturbo": ["id:getrandom", "id:libc"], "id:getrandom": ["id:cfg-if"],
                    "id:libc": [], "id:cfg-if": [],
                }


@pytest.mark.parametrize(("job_id", "command", "files"), [
    ("sdist", "check-sdist", "dist/xlsxturbo-*.tar.gz"), ("sbom", "generate-sboms", "sbom/*.cdx.json"),
])
def test_artifacts_are_checked_before_upload_and_before_publication(job_id: str, command: str, files: str) -> None:
    """An empty upload or a disconnected preflight must stop the release."""
    jobs = release_jobs()
    steps = jobs[job_id]["steps"]
    upload, = [step for step in steps if "actions/upload-artifact@" in step.get("uses", "")]
    guard, = [step for step in steps if step.get("run") == f"python3 {SCRIPT} {command}"]
    assert steps.index(guard) < steps.index(upload)
    assert upload["with"]["path"] == files
    assert upload["with"]["if-no-files-found"] == "error"
    assert job_id in jobs["release"]["needs"]
