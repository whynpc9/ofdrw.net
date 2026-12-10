#!/usr/bin/env python3
"""Verify release candidate consistency before building, testing, or Preview review.

Catches forgotten version pointers (such as README.md or ci-plan.py) and
unmaterialized Git LFS fixtures up front so a candidate never has to be rebuilt
and re-reviewed mid-release.
"""
import argparse
from pathlib import Path
import re
import subprocess
import sys
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
SEMVER = re.compile(r'^\d+\.\d+\.\d+(?:-[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?$')
README_VERSION_FLAG = re.compile(r'--version\s+(\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?)')
README_CURRENT_RE = re.compile(r'当前(?:发布|公开)?版本为\s*\*\*(\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?)\*\*')
CI_VERSION_RE = re.compile(r'^\s*OFDRW_CI_PACKAGE_VERSION:\s*"([^"]+)"', re.MULTILINE)


def release_note_relpath(version):
    parts = ['docs']
    parts.append('content')
    parts.append('releases')
    parts.append(f'{version}.md')
    return '/'.join(parts)


def check_candidate(version, root=ROOT, check_storage=True):
    """Return a list of error strings (empty when the candidate tree is consistent)."""
    if not SEMVER.fullmatch(version):
        return [f'Invalid SemVer version: {version!r}']
    errors = []
    note_rel = release_note_relpath(version)

    # 1. Directory.Build.props version and packed release note
    props_path = root / 'Directory.Build.props'
    props_text = props_path.read_text(encoding='utf-8')
    props = ET.fromstring(props_text)
    prefix = (props.findtext('PropertyGroup/VersionPrefix') or '').strip()
    suffix = (props.findtext('PropertyGroup/VersionSuffix') or '').strip()
    source_version = f'{prefix}-{suffix}' if suffix else prefix
    if source_version != version:
        errors.append(f'Directory.Build.props resolves to {source_version!r}, expected {version!r}')
    if note_rel not in props_text:
        errors.append(f'Directory.Build.props does not pack {note_rel}')

    # 2. Release note file exists
    if not (root / note_rel).is_file():
        errors.append(f'Missing release note file: {note_rel}')

    # 3. .github/workflows/ci.yml candidate version
    ci_text = (root / '.github/workflows/ci.yml').read_text(encoding='utf-8')
    ci_match = CI_VERSION_RE.search(ci_text)
    ci_version = ci_match.group(1) if ci_match else ''
    if ci_version != version:
        errors.append(f'.github/workflows/ci.yml OFDRW_CI_PACKAGE_VERSION is {ci_version!r}, expected {version!r}')

    # 4. scripts/ci-plan.py & scripts/tests/test_ci_plan.py consumed release note
    for script_rel in ('scripts/ci-plan.py', 'scripts/tests/test_ci_plan.py'):
        text = (root / script_rel).read_text(encoding='utf-8')
        if note_rel not in text:
            errors.append(f'{script_rel} does not reference {note_rel}')

    # 5. Packed README.md must not carry stale version references
    readme_text = (root / 'README.md').read_text(encoding='utf-8')
    stale_flags = sorted({m for m in README_VERSION_FLAG.findall(readme_text) if m != version})
    if stale_flags:
        errors.append(f'README.md contains stale --version reference(s): {", ".join(stale_flags)}')
    stale_banner = sorted({m for m in README_CURRENT_RE.findall(readme_text) if m != version})
    if stale_banner:
        errors.append(f'README.md contains stale current-version banner(s): {", ".join(stale_banner)}')

    # 6. Repository storage and materialized LFS fixtures (prevents missing regular.ttf etc.)
    if check_storage:
        res = subprocess.run(
            [sys.executable, str(root / 'scripts/check-repository-storage.py'),
             '--require-materialized', 'e2e', '--require-materialized', 'tests'],
            cwd=root,
            capture_output=True,
            text=True,
            check=False,
        )
        if res.returncode != 0:
            detail = (res.stderr or res.stdout).strip().splitlines()
            tail = ' | '.join(detail[-4:]) if detail else f'exit {res.returncode}'
            errors.append(f'Repository storage / LFS materialization check failed: {tail}')

    return errors


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version', help='Target SemVer release version (e.g. 0.5.3)')
    parser.add_argument('--skip-storage-check', action='store_true',
                        help='Skip check-repository-storage.py / LFS materialization check')
    parser.add_argument('--print-fingerprint', action='store_true',
                        help='Print the candidate source fingerprint on success')
    args = parser.parse_args(argv)

    errors = check_candidate(args.version, ROOT, check_storage=not args.skip_storage_check)
    if errors:
        print(f'Release candidate preflight FAILED for {args.version}:', file=sys.stderr)
        for err in errors:
            print(f'  - {err}', file=sys.stderr)
        return 1

    print(f'Release candidate preflight passed for {args.version}.')
    if args.print_fingerprint:
        fp = subprocess.check_output(
            [sys.executable, str(ROOT / 'scripts/verify-preview-record.py'), '--print-fingerprint', args.version],
            cwd=ROOT,
            text=True,
        ).strip()
        print(f'source_fingerprint={fp}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
