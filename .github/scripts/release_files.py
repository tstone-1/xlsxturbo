"""Check the release sdist and collect one CycloneDX inventory per shipped target."""

import argparse
import json
import subprocess
import tomllib
from pathlib import Path

TARGETS = (
    "x86_64-unknown-linux-gnu",
    "aarch64-unknown-linux-gnu",
    "x86_64-pc-windows-msvc",
    "x86_64-apple-darwin",
    "aarch64-apple-darwin",
)


def require_nonempty(path: Path) -> None:
    """Refuse a missing or zero-length release file."""
    if not path.is_file() or not path.stat().st_size:
        raise SystemExit(f"missing or empty release artifact: {path}")


def check_sdist() -> None:
    """Require the source distribution matching this checkout. Only this file goes to PyPI."""
    with Path("pyproject.toml").open("rb") as manifest:
        version = tomllib.load(manifest)["project"]["version"]
    expected = Path("dist") / f"xlsxturbo-{version}.tar.gz"
    require_nonempty(expected)
    if set(expected.parent.glob("xlsxturbo-*.tar.gz")) != {expected}:
        raise SystemExit(f"expected only {expected} in the sdist upload")


def keep_build_graph(report: Path, tree: str) -> None:
    """Keep CycloneDX component metadata and use the locked wheel build's dependency edges."""
    bom = json.loads(report.read_bytes())
    root = bom["metadata"]["component"]
    refs = {}
    for component in [root, *bom["components"]]:
        package = (component["name"], component["version"])
        if package in refs:
            raise SystemExit(f"ambiguous CycloneDX component {package} in {report}")
        refs[package] = component["bom-ref"]

    parents: list[str] = []
    dependencies: dict[str, set[str]] = {}
    for line in tree.splitlines():
        depth_text, label = line.split("\t", 1)
        depth = int(depth_text)
        name, version, *_ = label.split()
        package = (name, version.removeprefix("v"))
        if package not in refs:
            raise SystemExit(f"wheel dependency {package} is missing from {report}")
        ref = refs[package]
        if depth > len(parents) or (depth == 0 and (parents or ref != root["bom-ref"])):
            raise SystemExit(f"unexpected cargo tree entry for {report}: {line}")
        dependencies.setdefault(ref, set())
        if depth:
            dependencies[parents[depth - 1]].add(ref)
        parents[depth:] = [ref]
    if len(dependencies) < 2:
        raise SystemExit(f"cargo tree returned no wheel dependencies for {report}")
    # The crate also produces a standalone CLI. Maturin ships only the extension.
    extension, = [c for c in root["components"] if c["type"] == "library"]
    root["components"] = [extension]
    root["type"] = "library"
    bom["components"] = [c for c in bom["components"] if c["bom-ref"] in dependencies]
    bom["dependencies"] = [
        {"ref": ref, "dependsOn": sorted(children)} for ref, children in dependencies.items()
    ]
    report.write_text(json.dumps(bom, indent=2) + "\n", encoding="utf-8")


def generate_sboms() -> None:
    """Generate an independent inventory from each shipped target's build graph."""
    destination = Path("sbom")
    destination.mkdir()
    with Path("pyproject.toml").open("rb") as manifest:
        features = ",".join(tomllib.load(manifest)["tool"]["maturin"]["features"])
    for target in TARGETS:
        options = ["--target", target, "--features", features]
        # cargo metadata includes optional dependencies activated only by dev features.
        # cargo tree resolves the normal/build edges actually used for this target.
        tree = subprocess.run(  # noqa: S603 - fixed Cargo command with the project's build features
            ["cargo", "tree", "--locked", "--edges", "normal,build", "--no-dedupe",  # noqa: S607 - CI toolchain
             "--prefix", "depth", "--format", "\t{p}", *options],
            check=True, capture_output=True, text=True, encoding="utf-8",
        )
        # --all selects transitive dependencies. Only --target selects the platform.
        subprocess.run(  # noqa: S603 - fixed Cargo command with the project's build features
            ["cargo", "cyclonedx", "--format", "json", "--all", "--target-in-filename", *options],  # noqa: S607
            check=True,
        )
        output = Path(f"xlsxturbo_{target}.cdx.json")
        require_nonempty(output)
        keep_build_graph(output, tree.stdout)
        output.rename(destination / output.name)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=["check-sdist", "generate-sboms"])
    if parser.parse_args().command == "check-sdist":
        check_sdist()
    else:
        generate_sboms()
