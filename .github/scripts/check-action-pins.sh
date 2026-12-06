#!/usr/bin/env bash
# Resolve the SHA at each action's labelled release. The project's development
# environment contains PyYAML, also used by the workflow configuration tests.
set -eu
root="$(cd "$(dirname "$0")/../.." && pwd)"
for python in "$root/.venv/bin/python" "$root/.venv/Scripts/python.exe" python python3; do
    if "$python" -c 'import yaml' 2>/dev/null; then
        exec "$python" "$root/.github/scripts/check_action_pins.py"
    fi
done
echo "[FAIL] Python with PyYAML is required to read workflow actions." >&2
exit 1
