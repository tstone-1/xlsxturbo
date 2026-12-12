"""Tests coupling the CI/release workflows to the test suite's real dependencies.

The local `.venv` holds the whole `dev` extra, but the CI test jobs and the
release smoke test install a deliberately minimal set. That makes the local
environment a strict superset of CI, so **a new third-party import in `tests/`
cannot be validated locally** -- it passes here and fails only in CI, or worse,
only in a release.

That has now happened twice in two days:

1. `tests/test_docs_site.py` imported `yaml`, which was declared in the `dev`
   extra. The three `python-test*` jobs never install `dev`, so all three went
   red on `ModuleNotFoundError`.
2. Fixing those three left a fourth copy of the same list in
   `release.yml`'s smoke-test job, which failed the v0.19.0 release after every
   wheel had already built.

A comment saying "remember the other copies" was the fix after (1), and it did
not survive one day. This module is that rule written as code instead.
"""

from __future__ import annotations

import ast
import importlib.util
import os
import re
import subprocess
import sys
import tomllib
from collections.abc import Callable
from pathlib import Path

import pytest
import yaml

from tests.helpers import REPO_ROOT, repo_checkout_available

pytestmark = pytest.mark.skipif(
    not repo_checkout_available(),
    reason="workflow tests audit repository files, which a wheel install does not carry",
)

TESTS_DIR = REPO_ROOT / "tests"
REQUIREMENTS = REPO_ROOT / "requirements-test.txt"
# Dependencies whose declared range spans two majors, mapped to the layered file
# that holds one CI leg to the older major and the single override it declares.
OLDER_MAJOR_LEGS = {
    "pandas": (REPO_ROOT / "requirements-test-pandas2.txt", "pandas<3"),
    "polars": (REPO_ROOT / "requirements-test-polars1.txt", "polars<2"),
}
WORKFLOWS = REPO_ROOT / ".github" / "workflows"
DEPENDABOT = REPO_ROOT / ".github" / "dependabot.yml"
PYPROJECT = REPO_ROOT / "pyproject.toml"
UV_LOCK = REPO_ROOT / "uv.lock"

# Majors deliberately held back, mapped to the Python 3.x minor their next major
# requires. The hold is legitimate only while this project supports something
# older; once it does not, the entry -- and the Dependabot ignore behind it --
# must go.
#
# Empty as of 1.1.0: `pytest` lived here while the floor was 3.9, and raising it
# to 3.10 released the hold, exactly as the test below demanded.
HELD_BACK_MAJORS: dict[str, int] = {}

# Import name -> distribution name, for the few that differ. Guarded below
# against rot: an entry naming something `tests/` no longer imports fails.
DISTRIBUTION_NAMES = {"yaml": "pyyaml"}

# Packages that must never be re-inlined into a workflow's `pip install`.
# Listing them by name rather than pattern-matching every install line keeps the
# check specific: workflows legitimately install other things (maturin, pip-audit).
MUST_COME_FROM_REQUIREMENTS = ("pandas", "polars", "openpyxl", "pytest", "pyyaml")


def _is_third_party(name: str) -> bool:
    """Whether `name` resolves to an installed third-party distribution.

    Resolved at runtime rather than against a stdlib name list. `sys.
    stdlib_module_names` is available on every supported version since 1.1.0
    dropped 3.9 -- the reason this was written this way -- but it answers a
    weaker question: "not in the standard library" also includes a local module
    or a namespace package, neither of which belongs in a requirements file.
    Checking that the resolved origin is under `site-packages` answers the one
    that matters.
    """
    if name in {"xlsxturbo", "tests"}:
        return False
    try:
        spec = importlib.util.find_spec(name)
    except (ImportError, ValueError):
        return False
    if spec is None or spec.origin is None or spec.origin in {"built-in", "frozen"}:
        return False
    return "site-packages" in spec.origin.replace("\\", "/")


def _third_party_imports() -> set[str]:
    """Every third-party top-level module imported anywhere under `tests/`."""
    names: set[str] = set()
    for path in sorted(TESTS_DIR.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                names.update(alias.name.split(".")[0] for alias in node.names)
            elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                names.add(node.module.split(".")[0])
    # A parser that matches nothing reads exactly like a clean result.
    assert len(names) >= 5, f"only parsed {len(names)} imports from tests/: {sorted(names)}"
    return {name for name in names if _is_third_party(name)}


def _declared_requirements() -> set[str]:
    """Distribution names declared in requirements-test.txt, lowercased."""
    lines = REQUIREMENTS.read_text(encoding="utf-8").splitlines()
    names = {
        re.split(r"[<>=!~;\[]", line.strip(), maxsplit=1)[0].strip().lower()
        for line in lines
        if line.strip() and not line.lstrip().startswith("#")
    }
    assert names, "requirements-test.txt declared nothing"
    return names


class TestTestDependenciesAreDeclared:
    """Every package `tests/` imports is installable in CI."""

    def test_every_third_party_import_is_in_requirements(self) -> None:
        """No test can import something the CI jobs will not have installed."""
        imported = _third_party_imports()
        declared = _declared_requirements()
        missing = {
            name
            for name in imported
            if DISTRIBUTION_NAMES.get(name, name).lower() not in declared
        }
        assert not missing, (
            f"tests/ imports {sorted(missing)}, which requirements-test.txt does not "
            f"declare. CI installs only that file, so these will fail there and pass "
            f"locally. Declared: {sorted(declared)}"
        )

    def test_distribution_name_map_has_no_stale_entries(self) -> None:
        """The import-name alias map does not outlive the imports it maps.

        Without this, a removed import leaves an alias behind and the map slowly
        becomes a list of things that used to be true.
        """
        imported = _third_party_imports()
        stale = set(DISTRIBUTION_NAMES) - imported
        assert not stale, f"DISTRIBUTION_NAMES maps {sorted(stale)}, which tests/ no longer imports"


def _pytest_jobs_without_requirements(workflow: dict) -> set[str]:
    """Find jobs that invoke the suite before installing its shared requirements."""
    missing: set[str] = set()
    allowed = {REQUIREMENTS.name, *(path.name for path, _ in OLDER_MAJOR_LEGS.values())}
    for job_id, job in workflow["jobs"].items():
        installed = False
        for step in job.get("steps", ()):
            for line in step.get("run", "").splitlines():
                command = line.partition("#")[0].strip()
                if NEW_VENV.search(command):
                    installed = False
                if "if" not in step and re.match(r"(?:python3? -m )?pip install\s", command):
                    if re.search(r"(?:^|\s)-r\s+requirements-test\.txt(?:\s|$)", command):
                        installed = True
                    if re.search(r"(?:^|\s)-r\s+\$\{\{ matrix\.requirements \}\}(?:\s|$)", command):
                        matrix = job.get("strategy", {}).get("matrix", {})
                        files = set(matrix.get("requirements", ()))
                        files.update(leg["requirements"] for leg in matrix.get("include", ()) if "requirements" in leg)
                        installed = installed or bool(files and files <= allowed)
                runs_tests = re.match(r"(?:python3? -m )?pytest\b|python3? scripts/coverage_report\.py\b", command)
                if runs_tests and not installed:
                    missing.add(job_id)
    return missing


class TestWorkflowsUseTheSharedRequirements:
    """No workflow re-inlines the dependency list that drifted twice."""

    def test_no_workflow_inlines_a_test_dependency(self) -> None:
        """Test packages are installed via `-r requirements-test.txt`, not by name."""
        offenders: list[str] = []
        for workflow in sorted(WORKFLOWS.glob("*.yml")):
            for number, line in enumerate(workflow.read_text(encoding="utf-8").splitlines(), 1):
                if "pip install" not in line or "requirements-test.txt" in line:
                    continue
                for package in MUST_COME_FROM_REQUIREMENTS:
                    if re.search(rf'["\s]{re.escape(package)}[<>=!~"\s]', line):
                        offenders.append(f"{workflow.name}:{number} installs {package} inline")
        assert not offenders, (
            "these lines re-inline a dependency that belongs in requirements-test.txt, "
            f"which is how the list drifted before: {offenders}"
        )

    def test_the_jobs_that_run_pytest_install_the_requirements(self) -> None:
        """Each pytest job installs the shared requirements before starting its suite."""
        for name, workflow in _workflows().items():
            missing = _pytest_jobs_without_requirements(workflow)
            assert not missing, f"{name}: jobs run pytest without installing the test requirements: {sorted(missing)}"

    def test_an_install_in_another_job_or_after_pytest_does_not_count(self) -> None:
        """The Windows leg has only a comment before pytest and its install comes too late."""
        install = {"run": "pip install -r requirements-test.txt"}
        suite = {"run": "python -m pytest tests/ -q"}
        workflow = {"jobs": {
            "linux": {"steps": [install, suite]},
            "windows": {"steps": [{"run": "# pip install -r requirements-test.txt"}, suite, install]},
            "conditional": {"steps": [{"if": "false", **install}, suite]},
        }}
        assert _pytest_jobs_without_requirements(workflow) == {"windows", "conditional"}

    def test_every_matrix_requirements_file_must_install_test_dependencies(self) -> None:
        """A matrix with one build-only leg leaves that pytest job without its imports."""
        workflow = {"jobs": {"matrix-job": {
            "strategy": {"matrix": {
                "requirements": ["requirements-test.txt"],
                "include": [{"requirements": "requirements-build.txt"}],
            }},
            "steps": [{"run": "pip install -r ${{ matrix.requirements }}\npytest tests/"}],
        }}}
        assert _pytest_jobs_without_requirements(workflow) == {"matrix-job"}


BUILD_REQUIREMENTS = REPO_ROOT / "requirements-build.txt"
MATURIN_ACTION = "PyO3/maturin-action@"
MATURIN_VERSION_INPUT = "${{ needs.release-check.outputs.maturin-version }}"


def _build_backend_maturin_range() -> tuple[tuple[int, int], tuple[int, int]]:
    """The maturin floor and exclusive cap `pyproject.toml`'s `[build-system]` requires."""
    text = PYPROJECT.read_text(encoding="utf-8")
    match = re.search(
        r'^requires = \["maturin>=(\d+)\.(\d+),<(\d+)\.(\d+)', text, re.MULTILINE
    )
    assert match, "pyproject.toml declares no `maturin>=X.Y,<A.B` build requirement"
    numbers = [int(group) for group in match.groups()]
    return (numbers[0], numbers[1]), (numbers[2], numbers[3])


def _pinned_maturin() -> tuple[int, int, int]:
    """The exact maturin `requirements-build.txt` pins."""
    pins = re.findall(
        r"^maturin==(\d+)\.(\d+)\.(\d+)\s*$",
        BUILD_REQUIREMENTS.read_text(encoding="utf-8"),
        re.MULTILINE,
    )
    assert len(pins) == 1, f"{BUILD_REQUIREMENTS.name} must pin maturin exactly once, found {pins}"
    major, minor, patch = (int(part) for part in pins[0])
    return major, minor, patch


def _maturin_read_script() -> str:
    """The Python program `release-check` runs to read the pin, as written."""
    steps = _release_jobs()[RELEASE_CHECK]["steps"]
    scripts = [step["run"] for step in steps if step.get("id") == "maturin"]
    assert len(scripts) == 1, f"expected one step with id `maturin` in `{RELEASE_CHECK}`"
    return scripts[0].split("python - <<'EOF'\n", 1)[1].rsplit("EOF", 1)[0]


class TestWorkflowMaturinFloorsMatchTheBuildBackend:
    """A CI job or a release build that uses a maturin `pyproject.toml` does not allow.

    `[build-system] requires = ["maturin>=1.9,<2.0"]` is load-bearing: PEP 639
    `license-files` is what puts `THIRD-PARTY-LICENSES.md` into the wheel, and
    maturin gained it in 1.9.0. An older backend ignores the key and builds a
    wheel with no notice and no error (see `tests/test_third_party_licenses.py`,
    which pins the pyproject floor itself).

    The four `pip install "maturin>=..."` lines in `ci.yml` sat at `>=1.4` while
    pyproject said `>=1.9`, so every CI job was free to resolve a backend that
    could not honour the declaration the release depends on. Nothing compared
    the two numbers, because they live in different files and neither is wrong
    on its own.

    Since then one exact pin in `requirements-build.txt` serves both: the CI
    jobs install it, and the release hands it to maturin-action, which would
    otherwise take the newest maturin in the range at run time.
    """

    def test_the_pin_is_inside_the_build_backend_range(self) -> None:
        """The pin is at least the PEP 639 floor and below the cap."""
        floor, cap = _build_backend_maturin_range()
        pin = _pinned_maturin()
        assert floor <= pin[:2] < cap, (
            f"{BUILD_REQUIREMENTS.name} pins maturin {'.'.join(map(str, pin))}, outside "
            f"pyproject.toml's maturin>={floor[0]}.{floor[1]},<{cap[0]}.{cap[1]}; the floor "
            f"is what carries the PEP 639 license files into the wheel"
        )

    def test_every_job_that_builds_installs_the_pin(self) -> None:
        """A job running `maturin develop` gets maturin from the pin, never inline."""
        builders = set()
        for name, workflow in _workflows().items():
            for job_id, job in workflow["jobs"].items():
                installed = False
                for step in job.get("steps", ()):
                    for line in step.get("run", "").splitlines():
                        command = line.partition("#")[0].strip()
                        if NEW_VENV.search(command):
                            installed = False
                        if re.match(r"(?:python3? -m )?pip install\s", command):
                            assert not re.search(r"\bmaturin\b", command), (
                                f"{name} {job_id} names maturin inline"
                            )
                            if "if" not in step and re.search(r"-r\s+requirements-build\.txt(?:\s|$)", command):
                                installed = True
                        if re.match(r"maturin develop\b|python3? scripts/coverage_report\.py\b", command):
                            builders.add((name, job_id))
                            assert installed, f"{name} {job_id} builds before installing {BUILD_REQUIREMENTS.name}"
        assert ("ci.yml", "coverage") in builders, builders
        assert len(builders) >= 4, builders

    def test_every_release_build_uses_the_pin(self) -> None:
        """Each maturin-action use names the version `release-check` read."""
        jobs = _release_jobs()
        uses = [
            (job_id, step)
            for job_id, job in jobs.items()
            for step in job.get("steps", ())
            if str(step.get("uses", "")).startswith(MATURIN_ACTION)
        ]
        assert len(uses) >= 4, f"expected at least 4 maturin-action steps, found {len(uses)}"
        for job_id, step in uses:
            assert (step.get("with") or {}).get("maturin-version") == MATURIN_VERSION_INPUT, (
                f"release.yml {job_id}: maturin-action without `maturin-version: "
                f"{MATURIN_VERSION_INPUT}` builds with the newest maturin in the range"
            )
            assert RELEASE_CHECK in _needs(jobs[job_id]), (
                f"release.yml {job_id} reads `release-check`'s output but does not need it"
            )
        assert jobs[RELEASE_CHECK]["outputs"]["maturin-version"] == "${{ steps.maturin.outputs.version }}"

    def test_the_release_check_reads_the_pin_as_written(self, tmp_path: Path) -> None:
        """The step's own program turns the real pin into the action's `vX.Y.Z` tag."""
        output = tmp_path / "github_output"
        output.write_text("", encoding="utf-8")
        result = subprocess.run(  # noqa: S603 - the interpreter running this suite, no shell
            [sys.executable, "-c", _maturin_read_script()],
            cwd=REPO_ROOT,
            env={**os.environ, "GITHUB_OUTPUT": str(output)},
            capture_output=True,
            text=True,
            check=False,
        )
        assert result.returncode == 0, result.stdout + result.stderr
        expected = "v" + ".".join(map(str, _pinned_maturin()))
        assert output.read_text(encoding="utf-8") == f"version={expected}\n"

    def test_the_release_check_refuses_a_range(self, tmp_path: Path) -> None:
        """Control: the step fails when the file holds no exact pin."""
        (tmp_path / BUILD_REQUIREMENTS.name).write_text("maturin>=1.9,<2.0\n", encoding="utf-8")
        result = subprocess.run(  # noqa: S603 - the interpreter running this suite, no shell
            [sys.executable, "-c", _maturin_read_script()],
            cwd=tmp_path,
            env={**os.environ, "GITHUB_OUTPUT": str(tmp_path / "out")},
            capture_output=True,
            text=True,
            check=False,
        )
        assert result.returncode == 1, result.stdout + result.stderr
        assert "must pin maturin exactly once" in result.stdout


def _bounded_ranges() -> dict[str, tuple[int, int]]:
    """Package -> (floor major, ceiling major) for each `name>=X...,<Y` requirement.

    Requirements with no ceiling (`numpy`, `pyarrow`) are not in the result: an
    open range names no second major to hold a leg to.
    """
    text = REQUIREMENTS.read_text(encoding="utf-8")
    found = {
        name.lower(): (int(floor), int(ceiling))
        for name, floor, ceiling in re.findall(
            r"^([A-Za-z0-9_.-]+)>=(\d+)[^,\n]*,<(\d+)", text, re.MULTILINE
        )
    }
    # A parser that matches nothing would make every range look single-major.
    assert len(found) >= 5, f"only parsed {len(found)} bounded requirements: {sorted(found)}"
    return found


class TestBothMajorsOfATwoMajorRangeAreExercised:
    """A declared range is only supported at the end that CI actually runs.

    `requirements-test.txt` allows `pandas>=2.3.3,<4`, and pip resolves to the
    newest every time. Without a second leg, pandas 2 would be declared
    supported and never executed -- which is not a hypothetical: it was the state
    of this repository until 1.1.0, in the opposite direction. The ceiling said
    `<3` while pandas 3 was released and was what the developer machine ran, so
    local runs and CI had silently stopped testing the same library.

    pandas 3 changed defaults this project is directly exposed to (Copy-on-Write,
    PyArrow-backed strings as the default `str` dtype), so "type detection
    behaves the same on both" is a claim that deserves a job rather than an
    assumption. Both majors pass today; this keeps that measurable.

    polars joined when Python 3.15 was added to the matrix: polars 1.44.2, the
    last 1.x, cannot build a datetime column on 3.15, so the 3.15 leg needs
    polars 2 and the range became `>=1.44.2,<3`.

    This class was scoped to pandas until then, and said that a second
    two-major dependency would go unnoticed.
    `test_every_two_major_range_has_a_leg` is what notices now.
    """

    def test_every_two_major_range_has_a_leg(self) -> None:
        """The table above names exactly the requirements that span two majors.

        Both directions. A widened ceiling with no entry is a major declared
        and never run. An entry whose range narrowed back to one major is a
        file and a CI leg that are redundant and should go, with the entry,
        rather than linger as a second way of testing the only major left.
        """
        spanning = {
            name for name, (floor, ceiling) in _bounded_ranges().items() if ceiling - floor > 1
        }
        assert spanning == set(OLDER_MAJOR_LEGS), (
            f"requirements-test.txt spans two majors for {sorted(spanning)}, but "
            f"OLDER_MAJOR_LEGS has legs for {sorted(OLDER_MAJOR_LEGS)}. Add a layered "
            f"requirements file and a CI leg for a new one; remove both for one that "
            f"narrowed back to a single major."
        )

    @pytest.mark.parametrize("package", sorted(OLDER_MAJOR_LEGS))
    def test_the_layered_file_constrains_only_its_package(self, package: str) -> None:
        """The older-major file overrides one ceiling and re-uses every other floor.

        Layering is what keeps the floors single-sourced. A file that restated
        the dependency list would be another copy of it, which is the drift
        this module exists to prevent.
        """
        path, override = OLDER_MAJOR_LEGS[package]
        lines = [
            line.strip()
            for line in path.read_text(encoding="utf-8").splitlines()
            if line.strip() and not line.lstrip().startswith("#")
        ]
        assert lines[0] == "-r requirements-test.txt", (
            f"{path.name} must layer requirements-test.txt, not restate it; "
            f"its first directive is {lines[0]!r}"
        )
        overrides = lines[1:]
        assert overrides == [override], (
            f"{path.name} should override the {package} ceiling and nothing "
            f"else, but declares {overrides}"
        )

    @pytest.mark.parametrize("package", sorted(OLDER_MAJOR_LEGS))
    def test_a_workflow_actually_installs_it(self, package: str) -> None:
        """The leg exists in CI, not merely the file.

        The silent failure this guards: deleting the matrix `include` entry
        leaves the file in the tree, looking like coverage that no longer runs.
        """
        path, _ = OLDER_MAJOR_LEGS[package]
        job = _workflows()["ci.yml"]["jobs"]["python-test"]
        matrix = job["strategy"]["matrix"]
        legs = [leg for leg in matrix["include"] if leg["requirements"] == path.name]
        assert len(legs) == 1, f"expected one CI leg installing {path.name}"
        major = _bounded_ranges()[package][0]
        assert legs[0]["expected-major"] == f"{package}={major}"
        installs = [
            line.strip()
            for step in job["steps"]
            for line in step.get("run", "").splitlines()
            if PIP_INSTALL.search(line) and "requirements-build.txt" in line
        ]
        assert len(installs) == 1, installs
        assert "-r ${{ matrix.requirements }}" in installs[0].split("#")[0], installs[0]

    def test_resolved_major_is_checked_before_the_suite(self) -> None:
        """A mistakenly installed latest major must fail the dedicated older-major leg."""
        steps = _workflows()["ci.yml"]["jobs"]["python-test"]["steps"]
        check, = [step for step in steps if "EXPECTED_MAJOR" in step.get("env", {})]
        assert check["env"]["EXPECTED_MAJOR"] == "${{ matrix.expected-major }}"
        assert steps.index(check) < next(i for i, step in enumerate(steps) if "pytest tests/" in step.get("run", ""))
        script = check["run"].split("python - <<'PYTHON'\n")[1].rsplit("PYTHON", 1)[0]
        for expected, passes in [("", True), ("pandas=999", False)]:
            result = subprocess.run(  # noqa: S603 - executes the checked workflow step, no shell
                [sys.executable, "-c", script], env={**os.environ, "EXPECTED_MAJOR": expected},
                capture_output=True, text=True, check=False,
            )
            assert (result.returncode == 0) is passes, result.stderr
            if not passes:
                assert "expected pandas major 999" in result.stderr


def _project_version() -> str:
    """The version declared in pyproject.toml's `[project]` table."""
    return tomllib.loads(PYPROJECT.read_text(encoding="utf-8"))["project"]["version"]


def _locked_version(package: str) -> str:
    """The version `uv.lock` records for `package`."""
    lock = tomllib.loads(UV_LOCK.read_text(encoding="utf-8"))
    versions = [entry["version"] for entry in lock.get("package", []) if entry["name"] == package]
    assert versions, f"uv.lock has no [[package]] entry for {package}"
    return versions[0]


class TestTheLockfileTracksTheProjectVersion:
    """`uv.lock` pins this project itself, so a release has to re-lock.

    AGENTS.md already says to run `uv lock` when the dev dependencies change,
    and a version bump is such a change -- the lockfile records `xlsxturbo`'s
    own version. The 1.1.0 release did not re-lock, so the tracked lockfile went
    on resolving 0.21.0, and since the same commit raised `requires-python` to
    `>=3.10` it also kept resolution legs for an interpreter this project no
    longer supports. Nothing noticed: no job and no other test reads `uv.lock`.

    A failure here means one thing -- a version was bumped without `uv lock`.
    Run it and commit the result.
    """

    def test_the_locked_version_matches_pyproject(self) -> None:
        """The `xlsxturbo` entry in uv.lock names the version being shipped."""
        locked, declared = _locked_version("xlsxturbo"), _project_version()
        assert locked == declared, (
            f"uv.lock locks xlsxturbo {locked} while pyproject.toml declares {declared}. "
            f"Run `uv lock` and commit the result."
        )


def _oldest_supported_python_minor() -> int:
    """The 3.x minor named by `requires-python` in pyproject.toml."""
    text = PYPROJECT.read_text(encoding="utf-8")
    match = re.search(r'^requires-python\s*=\s*"[^"]*?>=\s*3\.(\d+)', text, re.MULTILINE)
    # A parser that matches nothing would make every hold below look justified.
    assert match, "could not read a `>=3.x` floor out of requires-python in pyproject.toml"
    return int(match.group(1))


def _majors_dependabot_ignores() -> set[str]:
    """Packages whose major updates Dependabot is configured to skip."""
    config = yaml.safe_load(DEPENDABOT.read_text(encoding="utf-8"))
    ignored: set[str] = set()
    for update in config["updates"]:
        for entry in update.get("ignore", ()):
            if "version-update:semver-major" in entry.get("update-types", ()):
                ignored.add(str(entry["dependency-name"]).lower())
    return ignored


class TestDependabotKeepsTestFloors:
    """The pip updates must not raise the floor of a supported range.

    Dependabot's default strategy for a range raises its lower bound on every
    release. On `requirements-test.txt` the lower bound is the oldest supported
    version, so PRs #68 and #70 would have dropped polars 1 and pandas 2 from
    CI while `docs/stability.md` still supported them. They failed only because
    the same PRs also widened the older-major legs, which
    `TestBothMajorsOfATwoMajorRangeAreExercised` caught; a floor-only bump of a
    one-major range would pass every other check.
    """

    def test_pip_updates_widen_only_when_necessary(self) -> None:
        """The setting that stops floor-raising PRs from being filed."""
        config = yaml.safe_load(DEPENDABOT.read_text(encoding="utf-8"))
        pip = [u for u in config["updates"] if u["package-ecosystem"] == "pip"]
        assert len(pip) == 1, (
            f"expected exactly one pip entry in {DEPENDABOT}, found {len(pip)}"
        )
        assert pip[0].get("versioning-strategy") == "increase-if-necessary", (
            f"the pip entry in {DEPENDABOT} must set "
            f"`versioning-strategy: increase-if-necessary`, found "
            f"{pip[0].get('versioning-strategy')!r}; the default raises the floor "
            f"of requirements-test.txt and drops a supported major from CI"
        )

    def test_older_major_legs_are_excluded(self) -> None:
        """Dependabot never scans a file whose job is to cap the older major.

        `increase-if-necessary` widens `pandas<3` to `<4` as soon as pandas 3
        is out, which silently turns the pandas 2 leg into a pandas 3 leg (PRs
        #77 and #87). Excluding the files is the only durable fix: a comment
        ignore is server-side state nobody can see, and it came back.
        """
        config = yaml.safe_load(DEPENDABOT.read_text(encoding="utf-8"))
        pip = next(u for u in config["updates"] if u["package-ecosystem"] == "pip")
        excluded = set(pip.get("exclude-paths", ()))
        legs = {path.name for path, _ in OLDER_MAJOR_LEGS.values()}
        assert legs, "OLDER_MAJOR_LEGS is empty, so this test examines nothing"
        missing = legs - excluded
        assert not missing, (
            f"the pip entry in {DEPENDABOT} does not list {sorted(missing)} under "
            f"`exclude-paths`; Dependabot will widen that leg's cap to the newest "
            f"major and CI stops testing the older one"
        )
        stale = {p for p in excluded if p.startswith("requirements-test-")} - legs
        assert not stale, (
            f"`exclude-paths` in {DEPENDABOT} still lists {sorted(stale)}, which is "
            f"no longer an older-major leg; remove it with the leg"
        )


class TestDeferredMajorUpgradesExpireWithTheirReason:
    """A silenced Dependabot PR stops arriving, so its reason needs a deadline.

    This worked once already: `pytest` 9 needs Python 3.10, the floor was 3.9,
    and the weekly PR was silenced by an `ignore` entry. An ignore is invisible
    once written -- the PR simply never comes back -- so nothing would have
    announced that the reason had expired. Tying it to `requires-python` meant
    raising the floor to 3.10 in 1.1.0 failed this test until the hold was
    released with it, which is exactly what happened.

    **`HELD_BACK_MAJORS` is currently empty, so two of the three tests below are
    dormant** -- they iterate an empty mapping and pass without examining
    anything. That is honest rather than clean: a zero population is not a clean
    result, and saying so is the point of this paragraph. The live one is
    `test_no_silenced_major_lacks_a_recorded_expiry`, which needs no entries to
    do its job and is what stops the next hold being written down nowhere.
    """

    def test_no_silenced_major_lacks_a_recorded_expiry(self) -> None:
        """Every Dependabot major-version ignore is registered here.

        The direction that stays live with no holds recorded, and the one that
        matters: an ignore added to `.github/dependabot.yml` on its own silences
        a PR forever with nothing to expire it. Registering the package in
        `HELD_BACK_MAJORS` is what subjects it to the test below.
        """
        unrecorded = _majors_dependabot_ignores() - set(HELD_BACK_MAJORS)
        assert not unrecorded, (
            f".github/dependabot.yml silences major updates for {sorted(unrecorded)} with "
            f"no entry in HELD_BACK_MAJORS, so nothing will ever say the hold expired. Add "
            f"each one, mapped to the Python 3.x minor its next major requires."
        )

    def test_each_hold_matches_the_supported_python_range(self) -> None:
        """Every held-back major is silenced exactly while its reason holds.

        Dormant while `HELD_BACK_MAJORS` is empty; see the class docstring.
        """
        oldest = _oldest_supported_python_minor()
        ignored = _majors_dependabot_ignores()
        for package, needs_minor in HELD_BACK_MAJORS.items():
            if oldest < needs_minor:
                assert package in ignored, (
                    f"{package}'s next major needs Python 3.{needs_minor} and this "
                    f"project supports 3.{oldest}, so the weekly PR cannot be merged. "
                    f"Add a semver-major ignore for {package} to .github/dependabot.yml, "
                    f"or drop it from HELD_BACK_MAJORS if the hold no longer applies."
                )
            else:
                assert package not in ignored, (
                    f"this project now requires Python 3.{oldest}, so {package}'s next "
                    f"major (which needs 3.{needs_minor}) is installable and the hold is "
                    f"obsolete. Remove the ignore from .github/dependabot.yml, raise the "
                    f"floor in requirements-test.txt, and drop the entry here."
                )

    def test_every_hold_names_a_package_the_suite_installs(self) -> None:
        """The hold list does not outlive the dependency it is about.

        Same rot as DISTRIBUTION_NAMES above: an entry for a package the suite
        no longer uses reads as an active decision and is nothing of the kind.
        """
        declared = _declared_requirements()
        stale = {package for package in HELD_BACK_MAJORS if package not in declared}
        assert not stale, (
            f"HELD_BACK_MAJORS holds back {sorted(stale)}, which requirements-test.txt "
            f"no longer declares"
        )


CHANGELOG = REPO_ROOT / "CHANGELOG.md"

# `## [1.2.3] - 2026-08-15`, `## [Unreleased]`, or the legacy unbracketed
# `## 0.10.0 - 2026-01-16` that 0.2.0, 0.5.0 and 0.10.0 still use.
_VERSION_HEADING = re.compile(r"^## \[(?P<version>\d[^\]]*)\](?P<rest>.*)$")


def _version_headings() -> list[tuple[str, str]]:
    """Every bracketed version heading in CHANGELOG.md, as (version, rest-of-line)."""
    return [
        (match.group("version"), match.group("rest"))
        for line in CHANGELOG.read_text(encoding="utf-8").splitlines()
        if (match := _VERSION_HEADING.match(line))
    ]


class TestChangelogHeadings:
    """A version heading must carry a date, because the release script matches a prefix.

    `.github/scripts/release-notes.sh` selects a section with
    `index($0, "## [<version>]") == 1` -- a prefix test that ignores the rest of
    the line. So `## [1.1.2] - Unreleased` is matched by tag `v1.1.2` exactly as
    a dated heading would be, and the release job publishes a GitHub Release
    whose notes came from a heading saying Unreleased. Nothing fails.

    Measured both ways against this repo's own CHANGELOG: the `- Unreleased`
    form exits 0 and prints the section; `## [Unreleased]`, which carries no
    version, exits 1 with "no CHANGELOG section found" and fails the release job
    before anything is published. Unreleased work therefore accumulates under
    `## [Unreleased]` and gets its number and date at release time (BUILD.md
    step 2). This test is that rule written as code, because the unsafe form is
    the one a habit from other repos produces.
    """

    def test_the_file_has_version_headings_to_check(self) -> None:
        """The emptiness control.

        `_VERSION_HEADING` matching nothing would make every assertion below
        pass over an empty list, which reads exactly like a clean result.
        """
        headings = _version_headings()
        assert len(headings) > 30, (
            f"only {len(headings)} bracketed version headings found in CHANGELOG.md; "
            f"the heading pattern has stopped matching and the checks below are inert"
        )

    def test_no_version_heading_is_marked_unreleased(self) -> None:
        """The failure this class exists for."""
        marked = [
            version
            for version, rest in _version_headings()
            if "unreleased" in rest.lower()
        ]
        assert not marked, (
            f"CHANGELOG.md has version heading(s) {marked} marked Unreleased. "
            f"release-notes.sh matches '## [<version>]' as a prefix, so tagging that "
            f"version publishes a release whose notes say Unreleased, and no job fails. "
            f"Use '## [Unreleased]' with no version until release time; BUILD.md step 2 "
            f"is where it gains its number and date."
        )

    def test_every_version_heading_carries_a_date(self) -> None:
        """A heading with a version but no date is half-renamed, which is the same bug."""
        undated = [
            version
            for version, rest in _version_headings()
            if not re.match(r"^ - \d{4}-\d{2}-\d{2}$", rest)
        ]
        assert not undated, (
            f"CHANGELOG.md version heading(s) {undated} lack a ' - YYYY-MM-DD' date. "
            f"A released version is dated; unreleased work belongs under '## [Unreleased]'."
        )


# `uses: <owner>/<repo>/<path>@<40-hex sha> # v<version>` in a workflow.
_CODEQL_PIN = re.compile(
    r"uses:\s*(github/codeql-action/[\w-]+)@([0-9a-f]{40})\s*#\s*(v[\d.]+)"
)


def _codeql_pins() -> dict[str, tuple[str, str]]:
    """Map each pinned `codeql-action` entry point to its (SHA, version comment)."""
    pins: dict[str, tuple[str, str]] = {}
    for workflow in sorted(WORKFLOWS.glob("*.yml")):
        for path, sha, version in _CODEQL_PIN.findall(
            workflow.read_text(encoding="utf-8")
        ):
            pins[path] = (sha, version)
    return pins


class TestCodeqlActionPinsMoveTogether:
    """`init`, `autobuild` and `analyze` must be pinned to one SHA.

    They are three entry points of one action reading one config file, and its
    ``getConfig`` throws ``Loaded a configuration file for version 'X', but
    running version 'Y'`` on any mismatch — so a workflow mixing versions fails
    CodeQL, whichever two agree.

    Dependabot files a separate PR per path, so ungrouped it produces three PRs
    that each move one pin. None can go green alone, and merging them in
    sequence reddens CodeQL on `main` until the last lands. That happened for
    4.37.4 -> 4.37.6 (PRs #32-34) and again for 4.37.6 -> 4.37.7 (#35-36),
    where the `open-pull-requests-limit` was full and the third PR was never
    filed at all — so merging both open ones would have left `analyze` behind
    with nothing to say so.

    `dependabot.yml`'s `groups:` entry is what makes them arrive as one PR.
    This is what fails if they drift regardless — a hand edit, a revert, or a
    group that stops matching.
    """

    def test_all_three_entry_points_are_pinned(self) -> None:
        """The emptiness control: a pattern that matches nothing passes vacuously."""
        pins = _codeql_pins()
        assert {
            "github/codeql-action/init",
            "github/codeql-action/autobuild",
            "github/codeql-action/analyze",
        } <= set(pins), (
            f"expected all three codeql-action entry points to be pinned in "
            f"{WORKFLOWS}, found {sorted(pins)}; the pin pattern has stopped "
            f"matching and the check below is inert"
        )

    def test_every_codeql_pin_names_the_same_sha(self) -> None:
        """The failure this class exists for."""
        pins = _codeql_pins()
        shas = {sha for sha, _ in pins.values()}
        assert len(shas) == 1, (
            f"codeql-action pins point at {len(shas)} different SHAs: "
            f"{ {path: sha for path, (sha, _) in pins.items()} }. They read one "
            f"shared config file and CodeQL fails on a version mismatch, so all "
            f"of them move in one commit or none do."
        )

    def test_every_codeql_pin_carries_the_same_version_comment(self) -> None:
        """A matching SHA under two labels means one comment is lying."""
        pins = _codeql_pins()
        versions = {version for _, version in pins.values()}
        assert len(versions) == 1, (
            f"codeql-action pins carry {len(versions)} different version comments: "
            f"{ {path: version for path, (_, version) in pins.items()} }. The SHAs "
            f"agree or the test above would have caught it, so at least one comment "
            f"is stale — which is invisible in a green build."
        )

    def test_dependabot_groups_the_codeql_action_paths(self) -> None:
        """Without the group the three PRs come back, one per entry point."""
        config = yaml.safe_load(DEPENDABOT.read_text(encoding="utf-8"))
        actions = [
            update
            for update in config["updates"]
            if update["package-ecosystem"] == "github-actions"
        ]
        assert len(actions) == 1, "expected one github-actions Dependabot entry"
        patterns = [
            pattern
            for group in actions[0].get("groups", {}).values()
            for pattern in group.get("patterns", ())
        ]
        assert any("codeql-action" in pattern for pattern in patterns), (
            "dependabot.yml no longer groups github/codeql-action*, so its three "
            "entry points will arrive as three PRs again, none of which can pass "
            "on its own"
        )


# `cargo install <crate>` with no version resolves to whatever crates.io serves
# on the day the job runs. `--locked` does not help: it pins the tool's
# *dependencies*, not the tool. The release job's SBOM step was unpinned, six
# lines above a comment recording that the Python SBOM tool had been unpinned,
# floated to 7.x and failed the v0.19.0 release on a renamed flag -- and the
# release path is the worse place for it: `github-release` needs the `sbom`
# artifact, and at the time the PyPI upload did not wait for `sbom`, so the
# upload had already happened. It waits for it now
# (`test_the_upload_waits_for_every_job_the_github_release_needs`), so a failure
# here stops the release before the upload instead.
CARGO_INSTALL = re.compile(r"cargo install\s+(?P<spec>[A-Za-z0-9_.@-]+)")


def _cargo_installs() -> list[tuple[str, int, str]]:
    """Every `cargo install <spec>` in a workflow, as (file, line, spec)."""
    found: list[tuple[str, int, str]] = []
    for path in sorted(WORKFLOWS.glob("*.yml")):
        for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            match = CARGO_INSTALL.search(line)
            if match:
                found.append((path.name, number, match.group("spec")))
    return found


class TestCargoInstalledToolsArePinned:
    """A workflow that installs a Rust tool must name its version.

    Two failure modes, and the second is the one that cost a release. An
    unpinned tool takes a breaking upgrade on some later run, with nothing in
    the diff to explain the red build. And an unpinned tool whose *binary* is
    cached under a fixed key -- which is what `ci.yml` did for `cargo-audit` --
    never moves at all: the version is whatever the first run happened to
    install, pinned in effect and written down nowhere, so a bump cannot reach
    the runner even deliberately.

    Writing `crate@version` fixes both: the version is in the diff, and where a
    cache key carries it, changing it is what misses the cache.
    """

    def test_the_scan_finds_the_install_lines_it_audits(self) -> None:
        """Control: a sweep matching nothing passes every assertion below."""
        installs = _cargo_installs()
        assert installs, (
            "no `cargo install` line was found in any workflow, so the pin check "
            "below is vacuous; the scan, not the workflows, is what to fix"
        )
        files = {name for name, _, _ in installs}
        assert {"ci.yml", "release.yml"} <= files, (
            "expected `cargo install` lines in both ci.yml (cargo-audit) and "
            f"release.yml (cargo-cyclonedx); found them only in {sorted(files)}"
        )

    def test_every_cargo_installed_tool_names_a_version(self) -> None:
        """`cargo install foo` is a floating dependency; `foo@1.2.3` is not."""
        unpinned = [
            f"{name}:{number} installs `{spec}`"
            for name, number, spec in _cargo_installs()
            if "@" not in spec
        ]
        assert not unpinned, (
            f"{len(unpinned)} `cargo install` line(s) name no version, so the tool "
            f"floats and a breaking release lands with nothing in the diff to "
            f"explain it: {unpinned}. Write `crate@X.Y.Z`; `--locked` pins the "
            f"tool's dependencies, not the tool."
        )

    def test_the_cargo_audit_cache_key_carries_its_version(self) -> None:
        """A cache key that never changes is a pin nobody can move.

        `ci.yml` caches `~/.cargo/bin/cargo-audit` and installs only on a miss.
        With the key fixed at `-bin-v1` the miss never happened again, so the
        pinned version below could be bumped and the runner would keep the old
        binary. The key has to move with the version or one of the two is
        decoration.
        """
        text = (WORKFLOWS / "ci.yml").read_text(encoding="utf-8")
        specs = [
            spec
            for name, _, spec in _cargo_installs()
            if name == "ci.yml" and spec.startswith("cargo-audit@")
        ]
        assert len(specs) == 1, (
            f"expected exactly one pinned `cargo install cargo-audit@...` in ci.yml, "
            f"found {specs}"
        )
        version = specs[0].split("@", 1)[1]
        assert f"cargo-audit-bin-{version}" in text, (
            f"ci.yml installs cargo-audit {version} but no cache key names that "
            f"version, so a cached older binary is used instead and the pin never "
            f"reaches the runner"
        )


# dev-docs/ holds sections moved out of AGENTS.md, so it gets the same check.
UV_RUN_DOCS = (
    "BUILD.md",
    "AGENTS.md",
    "CONTRIBUTING.md",
    *sorted(p.relative_to(REPO_ROOT).as_posix() for p in (REPO_ROOT / "dev-docs").glob("*.md")),
)
# `uv run` followed by whatever comes before the closing backtick or end of line.
# A bare mention with nothing after it (prose saying "a plain `uv run`") is not a
# command and is skipped.
_UV_RUN = re.compile(r"\buv run\b(?P<args>[^`\n]*)")
# The two flags that stop `uv run` from syncing the project venv first.
_NO_RESYNC_FLAGS = ("--no-sync", "--no-project")


def _uv_run_commands() -> list[tuple[str, int, str]]:
    """Every `uv run` command in the contributor docs, as (file, line number, text)."""
    found = []
    for name in UV_RUN_DOCS:
        for number, line in enumerate((REPO_ROOT / name).read_text(encoding="utf-8").splitlines(), 1):
            for match in _UV_RUN.finditer(line):
                if match.group("args").strip():
                    found.append((name, number, match.group(0).strip()))
    return found


class TestUvRunDoesNotResyncTheVenv:
    """Every documented `uv run` must carry `--no-sync` or `--no-project`.

    A plain `uv run` first syncs `.venv` exactly to `uv.lock` with no extras.
    Measured with `uv sync --dry-run`: 54 packages removed, including pytest,
    ruff, pyright, maturin, pandas, polars and mkdocs, and the `maturin develop`
    build replaced. During the 1.5.1 release BUILD.md's rebuild step did exactly
    that, one line before the suite it was preparing for.
    """

    def test_the_docs_contain_uv_run_commands_to_check(self) -> None:
        """The emptiness control: a pattern that matches nothing passes everything."""
        in_build = [c for c in _uv_run_commands() if c[0] == "BUILD.md"]
        assert len(in_build) >= 5, (
            f"only {len(in_build)} `uv run` commands found in BUILD.md; the pattern has "
            f"stopped matching and the check below is inert"
        )

    def test_no_documented_uv_run_resyncs_the_venv(self) -> None:
        """The failure this class exists for."""
        bare = [
            f"{name}:{number}: {text}"
            for name, number, text in _uv_run_commands()
            if not any(flag in text.split() for flag in _NO_RESYNC_FLAGS)
        ]
        assert not bare, (
            "these `uv run` commands would sync .venv to uv.lock and uninstall the dev "
            "tools and test dependencies; add `--no-sync` (or `--no-project` for a "
            "throwaway `--with` environment):\n" + "\n".join(bare)
        )


RELEASE_WORKFLOW = WORKFLOWS / "release.yml"
RELEASE_CHECK = "release-check"


def _release_jobs() -> dict[str, dict]:
    """The jobs of release.yml, by id."""
    jobs = yaml.safe_load(RELEASE_WORKFLOW.read_text(encoding="utf-8"))["jobs"]
    assert RELEASE_CHECK in jobs, (
        f"release.yml has no `{RELEASE_CHECK}` job, so every check below has nothing to "
        f"inspect; found jobs {sorted(jobs)}"
    )
    return jobs


def _needs(job: dict) -> list[str]:
    """A job's `needs`, as a list whichever form the workflow writes it in."""
    needs = job.get("needs", [])
    return [needs] if isinstance(needs, str) else list(needs)


def _version_check_script() -> str:
    """The Python program the release check's version step runs, as written."""
    steps = _release_jobs()[RELEASE_CHECK]["steps"]
    scripts = [
        step["run"]
        for step in steps
        if "tomllib" in step.get("run", "") and "python - <<'EOF'" in step.get("run", "")
    ]
    assert len(scripts) == 1, f"expected one version-check step in `{RELEASE_CHECK}`, found {len(scripts)}"
    body = scripts[0].split("python - <<'EOF'\n", 1)[1].rsplit("EOF", 1)[0]
    assert "GITHUB_REF_NAME" in body, "the version check does not read the tag"
    return body


class TestTheReleaseIsCheckedBeforeItIsUploaded:
    """Tag, version and release notes are checked before anything reaches PyPI.

    The release notes used to be extracted only in `github-release`, which needs
    `release`, the PyPI upload, and no step compared the tag with the package
    version. So a forgotten CHANGELOG entry failed after the upload, and a tag
    `v1.14.0` on a commit that still said 1.13.1 uploaded 1.13.1. An upload cannot
    be taken back, so the check is a job of its own that the upload needs.
    """

    @pytest.mark.parametrize("job_id", ["release", "github-release"])
    @pytest.mark.parametrize(("event", "ref", "publishes"), [
        ("push", "refs/tags/v1.2.3", True), ("push", "refs/heads/main", False),
        ("workflow_dispatch", "refs/heads/main", False), ("workflow_dispatch", "refs/tags/v1.2.3", False),
    ])
    def test_only_tag_pushes_publish(self, job_id: str, event: str, ref: str, publishes: bool) -> None:
        """Evaluate both publication guards for tagged and untagged runs."""
        predicates = {
            "github.event_name == 'push'": event == "push",
            "startsWith(github.ref, 'refs/tags/v')": ref.startswith("refs/tags/v"),
        }
        guard = _release_jobs()[job_id]["if"]
        assert all(predicates[part.strip()] for part in guard.split("&&")) is publishes

    def test_the_upload_needs_the_check(self) -> None:
        """The failure this class exists for: `release` must wait for the check."""
        jobs = _release_jobs()
        assert "release" in jobs, f"release.yml has no `release` job; found {sorted(jobs)}"
        assert RELEASE_CHECK in _needs(jobs["release"]), (
            f"the PyPI upload (`release`) does not need `{RELEASE_CHECK}`, so a tag with no "
            f"CHANGELOG section or the wrong package version can still be uploaded; it "
            f"needs {_needs(jobs['release'])}"
        )

    def test_the_upload_waits_for_every_job_the_github_release_needs(self) -> None:
        """A job that can fail the GitHub Release must finish before the upload.

        `github-release` needed `sbom` and `release` did not, so an `sbom` failure
        left a version on PyPI with no GitHub Release beside it.
        """
        jobs = _release_jobs()
        assert "github-release" in jobs, f"release.yml has no `github-release` job; found {sorted(jobs)}"
        others = [name for name in _needs(jobs["github-release"]) if name != "release"]
        assert "sbom" in others, (
            f"`github-release` no longer needs `sbom` ({_needs(jobs['github-release'])}); "
            "update this test to what the Release now depends on"
        )
        missing = [name for name in others if name not in _needs(jobs["release"])]
        assert not missing, (
            f"`github-release` needs {missing}, which the PyPI upload (`release`) does not wait "
            f"for, so their failure leaves a PyPI release without a GitHub Release; "
            f"`release` needs {_needs(jobs['release'])}"
        )

    def test_every_wheel_build_waits_for_the_check(self) -> None:
        """A wrong tag fails in seconds instead of after every wheel has built."""
        jobs = _release_jobs()
        builders = [
            name
            for name, job in jobs.items()
            if any("maturin-action" in step.get("uses", "") for step in job.get("steps", []))
        ]
        assert len(builders) >= 4, f"found only {builders} building with maturin-action; the scan stopped matching"
        late = [name for name in builders if RELEASE_CHECK not in _needs(jobs[name])]
        assert not late, f"these build jobs start without waiting for `{RELEASE_CHECK}`: {late}"

    def test_the_check_runs_the_published_notes_script_on_the_tag(self) -> None:
        """The section checked is the one `github-release` publishes, found the same way."""
        runs = "\n".join(step.get("run", "") for step in _release_jobs()[RELEASE_CHECK]["steps"])
        assert 'bash .github/scripts/release-notes.sh "$GITHUB_REF_NAME"' in runs

    def test_the_check_holds_no_secrets_and_only_reads(self) -> None:
        """It runs on every tag before any approval, so it gets nothing it could leak or write."""
        job = _release_jobs()[RELEASE_CHECK]
        assert job.get("permissions") == {"contents": "read"}, job.get("permissions")
        assert "environment" not in job
        text = yaml.safe_dump(job)
        assert "secrets." not in text
        for step in job["steps"]:
            # The tag reaches the scripts through the environment, never interpolated.
            assert "${{" not in step.get("run", ""), step.get("name")

    @pytest.mark.parametrize(
        ("tag_for", "passes"),
        [(lambda version: f"v{version}", True), (lambda version: f"v{version}.1", False),
         (lambda version: version, False)],
        ids=["matching tag", "other version", "no v prefix"],
    )
    def test_the_version_check_compares_the_tag_with_both_manifests(
        self, tag_for: Callable[[str], str], passes: bool
    ) -> None:
        """Run the step's own program against this checkout's manifests."""
        tag = tag_for(_project_version())
        result = subprocess.run(  # noqa: S603 - the interpreter running this suite, no shell
            [sys.executable, "-c", _version_check_script()],
            cwd=REPO_ROOT,
            env={**os.environ, "GITHUB_REF_NAME": tag},
            capture_output=True,
            text=True,
            check=False,
        )
        assert (result.returncode == 0) is passes, result.stdout + result.stderr
        if not passes:
            assert "does not match the package version" in result.stdout

    @pytest.mark.parametrize(
        ("python_version", "rust_version", "named"),
        [("9.9.9", "9.9.8", "Cargo.toml says 9.9.8"), ("9.9.8", "9.9.9", "pyproject.toml says 9.9.8")],
        ids=["Cargo.toml behind", "pyproject.toml behind"],
    )
    def test_each_manifest_is_checked_on_its_own(
        self, tmp_path: Path, python_version: str, rust_version: str, named: str
    ) -> None:
        """A tag matching one manifest is refused while the other disagrees.

        The checkout's own manifests always agree, so the test above cannot tell a
        check of both from a check of either; these synthetic pairs can.
        """
        (tmp_path / "pyproject.toml").write_text(f'[project]\nversion = "{python_version}"\n', encoding="utf-8")
        (tmp_path / "Cargo.toml").write_text(f'[package]\nversion = "{rust_version}"\n', encoding="utf-8")
        result = subprocess.run(  # noqa: S603 - the interpreter running this suite, no shell
            [sys.executable, "-c", _version_check_script()],
            cwd=tmp_path,
            env={**os.environ, "GITHUB_REF_NAME": "v9.9.9"},
            capture_output=True,
            text=True,
            check=False,
        )
        assert result.returncode == 1, result.stdout + result.stderr
        assert named in result.stdout


# ---------------------------------------------------------------------------
# CI resolves only releases at least 3 days old
# ---------------------------------------------------------------------------

AGE_VARIABLE = "PIP_UPLOADED_PRIOR_TO"
AGE_VALUE = "P3D"
BOOTSTRAP_SCRIPT = ".github/scripts/pip_bootstrap.py"
BOOTSTRAP_REQUIREMENTS = REPO_ROOT / "requirements-bootstrap.txt"
# The first pip that reads a duration such as P3D. 26.0 knows the variable but
# rejects a duration; anything older ignores the variable without a word.
PIP_DURATION_FLOOR = (26, 1)
PIP_INSTALL = re.compile(r"\bpip install\b")
NEW_VENV = re.compile(r"-m venv\b")
PWSH_EXIT_GUARD = "if ($LASTEXITCODE) { exit $LASTEXITCODE }"


def _unguarded_pip_installs(job_id: str, job: dict) -> list[str]:
    """`pip install` lines in a job that no bootstrap precedes.

    Walks the job's `run` lines in order. The bootstrap counts from the line
    that runs it on; creating a venv cancels it, because the new venv brings
    the runner's own pip, which ignores the cutoff.
    """
    offenders: list[str] = []
    bootstrapped = False
    for step in job.get("steps", ()):
        for line in str(step.get("run", "")).splitlines():
            code = line.split("#", 1)[0]
            if NEW_VENV.search(code):
                bootstrapped = False
            if BOOTSTRAP_SCRIPT in code:
                bootstrapped = True
            elif PIP_INSTALL.search(code) and not bootstrapped:
                offenders.append(f"{job_id}: {code.strip()}")
    return offenders


def _pwsh_steps_hiding_a_failed_bootstrap(job_id: str, job: dict) -> list[str]:
    """Bootstrap lines whose failure a later command in a pwsh step would hide.

    GitHub fails a pwsh step on the exit code of its LAST command only. A step
    runs under pwsh unless it says `shell: bash` or its runner is not Windows;
    a runner given as an expression counts as possibly Windows.
    """
    runs_on = str(job.get("runs-on", ""))
    if runs_on.startswith(("ubuntu", "macos")):
        return []
    offenders: list[str] = []
    for step in job.get("steps", ()):
        if step.get("shell") == "bash":
            continue
        lines = [line.strip() for line in str(step.get("run", "")).splitlines() if line.strip()]
        for index, line in enumerate(lines):
            if BOOTSTRAP_SCRIPT not in line or index == len(lines) - 1:
                continue
            if lines[index + 1] != PWSH_EXIT_GUARD:
                offenders.append(f"{job_id}: {line}")
    return offenders


def _workflows() -> dict[str, dict]:
    return {
        path.name: yaml.safe_load(path.read_text(encoding="utf-8"))
        for path in sorted(WORKFLOWS.glob("*.yml"))
    }


class TestCiResolvesOnlyAgedReleases:
    """Every `pip install` in CI sees only releases at least 3 days old.

    The workflows set `PIP_UPLOADED_PRIOR_TO: P3D`, but the pip a runner's
    Python ships ignores that variable silently, so the variable alone protects
    nothing. Each job therefore installs the pinned pip through
    `.github/scripts/pip_bootstrap.py` first, which also proves the cutoff
    resolves an old pip under an old date.
    """

    def test_the_scan_finds_the_installs_it_audits(self) -> None:
        """A scan that finds no `pip install` would pass every check below."""
        installs = [
            line
            for workflow in _workflows().values()
            for job in workflow["jobs"].values()
            for step in job.get("steps", ())
            for line in str(step.get("run", "")).splitlines()
            if PIP_INSTALL.search(line.split("#", 1)[0])
        ]
        assert len(installs) >= 10, f"expected at least 10 `pip install` lines, found {installs}"

    def test_every_workflow_that_installs_sets_the_cutoff(self) -> None:
        """The variable is set once per workflow, so no job can be left out."""
        for name, workflow in _workflows().items():
            if not PIP_INSTALL.search((WORKFLOWS / name).read_text(encoding="utf-8")):
                continue
            value = (workflow.get("env") or {}).get(AGE_VARIABLE)
            assert value == AGE_VALUE, (
                f"{name} installs with pip but its top-level env sets {AGE_VARIABLE}={value!r}, "
                f"expected {AGE_VALUE!r}"
            )

    def test_jobs_and_steps_keep_the_workflow_cutoff(self) -> None:
        """A package exception cannot relax the age limit on the rest of the install."""
        for name, workflow in _workflows().items():
            for job_id, job in workflow["jobs"].items():
                for scope in (job, *job.get("steps", ())):
                    env = scope.get("env", {})
                    assert env.get(AGE_VARIABLE, AGE_VALUE) == AGE_VALUE, (name, job_id, env)

    def test_every_pip_install_follows_the_bootstrap(self) -> None:
        """No install runs under the runner's pip, which ignores the cutoff."""
        offenders = [
            f"{name} {offender}"
            for name, workflow in _workflows().items()
            for job_id, job in workflow["jobs"].items()
            for offender in _unguarded_pip_installs(job_id, job)
        ]
        assert not offenders, (
            f"these `pip install` lines run under a pip that ignores {AGE_VARIABLE}; "
            f"run `python {BOOTSTRAP_SCRIPT}` first (again after `python -m venv`): {offenders}"
        )

    def test_the_scan_flags_an_install_before_the_bootstrap(self) -> None:
        """Control: the order check can fail, and a new venv resets it."""
        job = {
            "steps": [
                {"run": f"python {BOOTSTRAP_SCRIPT}\npip install a"},
                {"run": "python -m venv .venv\npip install b"},
            ]
        }
        assert _unguarded_pip_installs("control", job) == ["control: pip install b"]

    def test_no_pwsh_step_hides_a_failed_bootstrap(self) -> None:
        """A failed bootstrap on Windows fails its step."""
        offenders = [
            f"{name} {offender}"
            for name, workflow in _workflows().items()
            for job_id, job in workflow["jobs"].items()
            for offender in _pwsh_steps_hiding_a_failed_bootstrap(job_id, job)
        ]
        assert not offenders, (
            f"a pwsh step fails only on its last command; follow the bootstrap with "
            f"`{PWSH_EXIT_GUARD}` or set `shell: bash`: {offenders}"
        )

    def test_the_pwsh_scan_flags_an_unguarded_bootstrap(self) -> None:
        """Control: a Windows step without the guard is reported, bash is not."""
        run = f"python {BOOTSTRAP_SCRIPT}\npip install a"
        windows = {"runs-on": "windows-latest", "steps": [{"run": run}]}
        assert _pwsh_steps_hiding_a_failed_bootstrap("w", windows) == [f"w: python {BOOTSTRAP_SCRIPT}"]
        windows["steps"][0]["shell"] = "bash"
        assert _pwsh_steps_hiding_a_failed_bootstrap("w", windows) == []

    def test_the_bootstrap_pins_a_pip_that_reads_durations(self) -> None:
        """An exact pin with hashes, because the runner's pip ignores the cutoff."""
        text = BOOTSTRAP_REQUIREMENTS.read_text(encoding="utf-8")
        match = re.search(r"^pip==(\d+)\.(\d+)(?:\.\d+)?\s", text, re.MULTILINE)
        assert match, f"{BOOTSTRAP_REQUIREMENTS.name} must pin pip exactly (`pip==X.Y`)"
        version = (int(match.group(1)), int(match.group(2)))
        assert version >= PIP_DURATION_FLOOR, (
            f"pip {version} cannot read {AGE_VARIABLE}={AGE_VALUE}; it needs {PIP_DURATION_FLOOR} or later"
        )
        hashes = re.findall(r"--hash=sha256:[0-9a-f]{64}\b", text)
        assert len(hashes) >= 1, f"{BOOTSTRAP_REQUIREMENTS.name} pins pip without a hash"

    def test_pip_audit_resolves_nothing(self) -> None:
        """pip-audit's own venv would resolve with the runner's pip, without the cutoff."""
        runs = [
            line
            for workflow in _workflows().values()
            for job in workflow["jobs"].values()
            for step in job.get("steps", ())
            for line in str(step.get("run", "")).splitlines()
            if line.strip().startswith("pip-audit ")
        ]
        assert runs, "no workflow runs pip-audit, so this check is vacuous"
        for line in runs:
            for flag in ("--no-deps", "--disable-pip"):
                assert flag in line, (
                    f"`{line.strip()}` lacks {flag}, so pip-audit resolves the list again "
                    f"in a venv of its own"
                )

    @pytest.mark.parametrize("ecosystem", ["pip", "cargo"])
    def test_dependabot_waits_as_long_as_ci(self, ecosystem: str) -> None:
        """A Dependabot PR for a younger release could not resolve in CI."""
        config = yaml.safe_load(DEPENDABOT.read_text(encoding="utf-8"))
        entries = [u for u in config["updates"] if u["package-ecosystem"] == ecosystem]
        assert len(entries) == 1, f"expected one {ecosystem} entry in {DEPENDABOT}"
        days = (entries[0].get("cooldown") or {}).get("default-days", 0)
        assert days >= 3, f"the {ecosystem} entry in {DEPENDABOT} has cooldown default-days {days}, needs 3"
