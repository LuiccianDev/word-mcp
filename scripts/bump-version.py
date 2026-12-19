#!/usr/bin/env python3
"""
Automated Semantic Version Bumper for Word MCP.

Supports automatic semantic bumping (patch, minor, major) or explicit version string.
Synchronizes version across pyproject.toml, manifest.json, CHANGELOG.md, and docs/TOOLS.md.

Usage:
    python3 scripts/bump-version.py --type patch
    python3 scripts/bump-version.py --type minor
    python3 scripts/bump-version.py --type major
    python3 scripts/bump-version.py --type custom --custom 2.1.0
    python3 scripts/bump-version.py 2.0.1
"""

from __future__ import annotations

import argparse
import os
import re
from datetime import date
from pathlib import Path


def get_current_version(pyproject_path: Path) -> str:
    if not pyproject_path.is_file():
        raise FileNotFoundError(f"pyproject.toml not found at {pyproject_path}")
    content = pyproject_path.read_text(encoding="utf-8")
    match = re.search(r'(?m)^version = "([^"]+)"', content)
    if not match:
        raise ValueError("Could not find 'version = \"...\"' in pyproject.toml")
    return match.group(1).strip()


def calculate_next_version(
    current: str, bump_type: str, custom_version: str | None = None
) -> str:
    if bump_type == "custom":
        if not custom_version:
            raise ValueError(
                "custom_version must be provided when bump_type is 'custom'"
            )
        next_version = custom_version.lstrip("v").strip()
        if not re.fullmatch(r"\d+\.\d+\.\d+", next_version):
            raise ValueError(
                f"Custom version '{custom_version}' must use MAJOR.MINOR.PATCH format"
            )
        return next_version

    # Parse semver (e.g., 2.0.0)
    match = re.match(r"^(\d+)\.(\d+)\.(\d+)(.*)$", current)
    if not match:
        raise ValueError(
            f"Current version '{current}' is not standard semver (major.minor.patch)"
        )

    major = int(match.group(1))
    minor = int(match.group(2))
    patch = int(match.group(3))

    if bump_type == "patch":
        patch += 1
    elif bump_type == "minor":
        minor += 1
        patch = 0
    elif bump_type == "major":
        major += 1
        minor = 0
        patch = 0
    else:
        raise ValueError(f"Unknown bump type: {bump_type}")

    return f"{major}.{minor}.{patch}"


def _update_pyproject(pyproject_path: Path, new_version: str, dry_run: bool) -> None:
    if not pyproject_path.is_file():
        return
    content = pyproject_path.read_text(encoding="utf-8")
    updated = re.sub(
        r'(?m)^version = "[^"]+"',
        f'version = "{new_version}"',
        content,
        count=1,
    )
    if not dry_run:
        pyproject_path.write_text(updated, encoding="utf-8")
    print(f"  [OK] {pyproject_path.name} -> {new_version}")


def _update_manifest(manifest_path: Path, new_version: str, dry_run: bool) -> None:
    if not manifest_path.is_file():
        return
    content = manifest_path.read_text(encoding="utf-8")
    updated, replacements = re.subn(
        r'("version"\s*:\s*")[^"]+(")',
        rf"\g<1>{new_version}\g<2>",
        content,
        count=1,
    )
    if not replacements:
        print(f"  [WARN] {manifest_path.name} has no version field to update")
        return
    if not dry_run:
        manifest_path.write_text(updated, encoding="utf-8")
    print(f"  [OK] {manifest_path.name} -> {new_version}")


def _update_changelog(changelog_path: Path, new_version: str, dry_run: bool) -> None:
    if not changelog_path.is_file():
        return
    content = changelog_path.read_text(encoding="utf-8")
    if f"[{new_version}]" in content:
        return
    if "## [Unreleased]" not in content:
        raise ValueError("CHANGELOG.md must contain an '## [Unreleased]' section")
    today_str = date.today().isoformat()
    target_header = f"## [{new_version}] - {today_str}"
    updated = content.replace(
        "## [Unreleased]",
        f"## [Unreleased]\n\n---\n\n{target_header}",
        1,
    )
    if not dry_run:
        changelog_path.write_text(updated, encoding="utf-8")
    print(f"  [OK] {changelog_path.name} promoted [Unreleased] -> {new_version}")


def _update_tools_doc(tools_doc: Path, new_version: str, dry_run: bool) -> None:
    if not tools_doc.is_file():
        return
    content = tools_doc.read_text(encoding="utf-8")
    updated = re.sub(
        r"(?m)^\*Last updated: .*\*$",
        f"*Last updated: {date.today().strftime('%B %Y')}*",
        content,
        count=1,
    )
    updated = re.sub(
        r"(?m)^\*Version: [^*]+\*$",
        f"*Version: {new_version}*",
        updated,
        count=1,
    )
    if not dry_run:
        tools_doc.write_text(updated, encoding="utf-8")
    print(f"  [OK] docs/TOOLS.md -> {new_version}")


def _export_github_output(new_version: str) -> None:
    github_output = os.environ.get("GITHUB_OUTPUT")
    if not github_output or not Path(github_output).is_file():
        return
    with open(github_output, "a", encoding="utf-8") as f:
        f.write(f"version={new_version}\n")
        f.write(f"tag=v{new_version}\n")
    print(
        f"  [OK] Exported version={new_version} and tag=v{new_version} to $GITHUB_OUTPUT"
    )


def bump_files(new_version: str, repo_root: Path, dry_run: bool = False) -> None:
    print(f">>> Bumping to version: {new_version} (dry_run={dry_run})")
    _update_pyproject(repo_root / "pyproject.toml", new_version, dry_run)
    _update_manifest(repo_root / "manifest.json", new_version, dry_run)
    _update_changelog(repo_root / "CHANGELOG.md", new_version, dry_run)
    _update_tools_doc(repo_root / "docs" / "TOOLS.md", new_version, dry_run)
    _export_github_output(new_version)


def main() -> None:
    parser = argparse.ArgumentParser(description="Bump project version")
    parser.add_argument(
        "version", nargs="?", default=None, help="Explicit new version (e.g. 2.0.1)"
    )
    parser.add_argument(
        "--type",
        choices=["patch", "minor", "major", "custom"],
        default=None,
        help="Semantic version bump type (patch, minor, major, custom)",
    )
    parser.add_argument(
        "--custom", default=None, help="Custom version string when --type is custom"
    )
    parser.add_argument(
        "--dry-run", action="store_true", help="Calculate without modifying files"
    )

    args = parser.parse_args()

    if args.type == "custom" and not args.custom and not args.version:
        parser.error("--custom is required when --type custom is used")

    repo_root = Path(__file__).resolve().parent.parent
    pyproject_path = repo_root / "pyproject.toml"

    current_ver = get_current_version(pyproject_path)
    print(f"Current version in pyproject.toml: {current_ver}")

    if args.version:
        new_version = args.version.lstrip("v").strip()
    elif args.type == "custom" or (args.type is None and args.custom):
        new_version = calculate_next_version(current_ver, "custom", args.custom)
    elif args.type:
        new_version = calculate_next_version(current_ver, args.type, args.custom)
    else:
        # Default to patch
        new_version = calculate_next_version(current_ver, "patch")

    bump_files(new_version, repo_root, dry_run=args.dry_run)
    print(f"\nSuccessfully resolved next version: {new_version} (Tag: v{new_version})")


if __name__ == "__main__":
    main()
