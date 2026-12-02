"""Drive the Windows Excel checker with a stand-in COM server."""

import shutil
import subprocess
from pathlib import Path

import pytest

from tests.helpers import REPO_ROOT, repo_checkout_available

PWSH = shutil.which("pwsh")
pytestmark = pytest.mark.skipif(not repo_checkout_available() or not PWSH, reason="needs source checkout and pwsh")


@pytest.mark.parametrize(("scenario", "state", "code"), [
    ("success", "OPENS", 0), ("refused", "REFUSED", 1), ("disconnect", "UNAVAILABLE", 2),
])
def test_excel_open_result(tmp_path: Path, scenario: str, state: str, code: int) -> None:
    """A lost transport gives exit 2 even when the control already opened."""
    script = REPO_ROOT / "scripts" / "excel_open_check.ps1"
    for name in ("control", "candidate"):
        (tmp_path / name).touch()
    harness = tmp_path / "probe.ps1"
    harness.write_text(
        """param($probe, $scenario)
class Books {
    [object] Open([string]$file, [int]$links, [bool]$readonly) {
        if ([IO.Path]::GetFileName($file) -eq 'candidate') {
            if ($global:scenario -eq 'refused') {
                throw [Runtime.InteropServices.COMException]::new('Excel rejected file', -2146827284)
            }
            if ($global:scenario -eq 'disconnect') {
                throw [Runtime.InteropServices.COMException]::new('RPC server unavailable', -2147023174)
            }
        }
        return [pscustomobject]@{} | Add-Member ScriptMethod Close { param($save) } -PassThru
    }
}
function New-Object([string]$ComObject) {
    if ($ComObject -ne 'Excel.Application') { throw 'Unexpected COM class' }
    return [pscustomobject]@{ Visible=$false; DisplayAlerts=$false; Path=$PWD.Path; Workbooks=[Books]::new() } |
        Add-Member ScriptMethod Quit {} -PassThru
}
$global:scenario = $scenario
& $probe -Control control -NoDialog candidate
exit $LASTEXITCODE
""", encoding="utf-8")
    assert PWSH is not None
    run = subprocess.run(  # noqa: S603 - fixed test harness and resolved interpreter
        [PWSH, "-NoProfile", "-File", str(harness), str(script), scenario],
        cwd=tmp_path, capture_output=True, text=True,
    )
    assert run.returncode == code, run.stdout + run.stderr
    assert "[OK] control opens" in run.stdout
    assert any(line.startswith(state + " ") and "candidate" in line for line in run.stdout.splitlines()), run.stdout
