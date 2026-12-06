"""Enumerate action references from workflow YAML, then verify every remote pin."""

from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

import yaml


def fields(node: yaml.Node) -> dict[str, yaml.Node]:
    if not isinstance(node, yaml.MappingNode):
        raise ValueError("expected a YAML mapping")
    return {key.value: value for key, value in node.value}


def workflow_pins(path: Path) -> set[tuple[str, str, str]]:
    text = path.read_text(encoding="utf-8")
    document = yaml.compose(text, Loader=yaml.BaseLoader)
    pins = set()
    for job in fields(fields(document)["jobs"]).values():
        job_fields = fields(job)
        calls = [job_fields["uses"]] if "uses" in job_fields else []
        if "steps" in job_fields:
            for step in job_fields["steps"].value:
                step_fields = fields(step)
                if "uses" in step_fields:
                    calls.append(step_fields["uses"])
        for ref in calls:
            site = f"{path.name}:{ref.start_mark.line + 1}"
            if not isinstance(ref, yaml.ScalarNode):
                raise ValueError(f"{site}: expected an action reference")
            if ref.value.startswith(("./", "docker://")):
                continue  # Local actions and container images have no GitHub release tag.
            match = re.fullmatch(r"([\w.-]+/[\w.-]+)(?:/[\w./-]+)?@([0-9a-f]{40})", ref.value)
            if not match:
                raise ValueError(f"{site}: remote action requires a full commit SHA")
            # Use the YAML node's end to locate its comment, including quoted
            # values. A source scan for 'uses:' would also match shell scripts.
            tail = text[ref.end_mark.index:].partition("\n")[0]
            comment = re.fullmatch(r"\s*#\s*(\S.*?)\s*", tail)
            if not comment:
                raise ValueError(f"{site}: missing action version comment")
            label = comment[1]
            if not (re.fullmatch(r"v?\d+\.\d+\.\d+(?:[-+][\w.-]+)?", label)
                    or re.fullmatch(r"[\w./-]+ branch \(no tag\)", label)):
                raise ValueError(f"{site}: expected a full version or an explicit untagged branch comment")
            pins.add((match[1], match[2], label))
    return pins


def main() -> int:
    directory = Path(__file__).resolve().parents[1] / "workflows"
    pins = set()
    for path in sorted([*directory.glob("*.yml"), *directory.glob("*.yaml")]):
        pins.update(workflow_pins(path))
    checked = skipped = failed = 0
    for repo, sha, label in sorted(pins):
        if label.endswith(" branch (no tag)"):
            skipped += 1
            continue
        result = subprocess.run(
            ["gh", "api", f"repos/{repo}/commits/{label}", "--jq", ".sha"],
            capture_output=True, text=True, check=False,
        )
        checked += 1
        if result.returncode or result.stdout.strip() != sha:
            print(f"[FAIL] {repo}: {label} does not resolve to {sha}")
            failed += 1
        else:
            print(f"[OK] {repo} {label} == {sha[:10]}")
    print(f"checked={checked} failed={failed} skipped={skipped}")
    return int(checked == 0 or failed != 0)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ValueError, KeyError, OSError, yaml.YAMLError) as exc:
        sys.exit(f"[FAIL] {exc}")
