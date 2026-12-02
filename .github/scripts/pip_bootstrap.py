"""Install the pinned pip and prove that it honours the upload-age cutoff.

Run with the interpreter whose pip the job uses, before any other
`pip install`: `python .github/scripts/pip_bootstrap.py`, after activating a
venv when the job uses one (a new venv carries its own, older pip).

The workflows set `PIP_UPLOADED_PRIOR_TO: P3D`. A pip older than 26.1 ignores
that variable without a word (26.0 knows it but rejects a duration), so a job
that skipped this step would install fresh releases and still go green. This
script fails the job instead when the cutoff is missing or has no effect.

The proof resolves `pip` itself under a fixed cutoff of 2024-01-01: the newest
pip uploaded before then is 23.3.2 (24.0 followed on 2024-02-03). Getting any
other answer means pip did not apply the variable, or the index served no
upload times, and in both cases the real cutoff would do nothing either.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

VARIABLE = "PIP_UPLOADED_PRIOR_TO"
MINIMUM = (26, 1)
CONTROL_CUTOFF = "2024-01-01T00:00:00Z"
CONTROL_EXPECTED = "23.3.2"
BOOTSTRAP = Path(__file__).resolve().parents[2] / "requirements-bootstrap.txt"


def _pip(args: list[str], env: dict[str, str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(  # noqa: S603 - this interpreter's pip, fixed arguments, no shell
        [sys.executable, "-m", "pip", "--disable-pip-version-check", *args],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )


def _fail(message: str, result: subprocess.CompletedProcess[str] | None = None) -> None:
    print(f"[FAIL] {message}", file=sys.stderr)
    if result is not None:
        print(result.stdout, file=sys.stderr)
        print(result.stderr, file=sys.stderr)
    sys.exit(1)


def _resolved_pip(cutoff: str) -> str:
    """The pip version a fresh resolve picks under `cutoff`, via the variable."""
    env = {**os.environ, VARIABLE: cutoff}
    result = _pip(
        ["install", "--dry-run", "--ignore-installed", "--no-deps", "--quiet", "--report", "-", "pip"],
        env,
    )
    if result.returncode != 0:
        _fail(f"pip could not resolve itself under {VARIABLE}={cutoff}", result)
    installs = json.loads(result.stdout)["install"]
    if len(installs) != 1:
        _fail(f"expected one package in the dry-run report, found {len(installs)}", result)
    return str(installs[0]["metadata"]["version"])


def main() -> None:
    """Install the pinned pip, then check its version and the cutoff."""
    cutoff = os.environ.get(VARIABLE)
    if not cutoff:
        _fail(f"{VARIABLE} is not set; the workflow must set it at the top level")

    # The pin and its hashes, not the cutoff, protect this one install: the pip
    # running it is the runner's and may not know the variable.
    env = {key: value for key, value in os.environ.items() if key != VARIABLE}
    result = _pip(["install", "--require-hashes", "-r", str(BOOTSTRAP)], env)
    if result.returncode != 0:
        _fail(f"installing {BOOTSTRAP.name} failed", result)

    version = subprocess.run(
        [sys.executable, "-c", "import pip; print(pip.__version__)"],
        capture_output=True,
        text=True,
        check=True,
    ).stdout.strip()
    parts = tuple(int(part) for part in version.split(".")[:2])
    if parts < MINIMUM:
        _fail(f"pip {version} is installed; the cutoff needs pip >= {'.'.join(map(str, MINIMUM))}")
    print(f"[OK] pip {version} in {sys.executable}")

    control = _resolved_pip(CONTROL_CUTOFF)
    if control != CONTROL_EXPECTED:
        _fail(
            f"under {VARIABLE}={CONTROL_CUTOFF} pip resolved itself to {control}, "
            f"expected {CONTROL_EXPECTED}; the cutoff is not taking effect"
        )
    print(f"[OK] control: {VARIABLE}={CONTROL_CUTOFF} resolves pip {control}")

    current = _resolved_pip(cutoff)
    print(f"[OK] {VARIABLE}={cutoff} is accepted; newest pip it allows is {current}")


if __name__ == "__main__":
    main()
