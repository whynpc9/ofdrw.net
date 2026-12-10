#!/usr/bin/env python3
"""Run Ofdrw.Net.sln test assemblies with safe two-bucket parallelism.

Assemblies that launch LibreOffice or run timing-sensitive process-supervisor /
socket assertions stay in the ``isolated`` bucket and always execute one at a
time with ``-m:1`` so they experience zero CPU contention. All other test
assemblies are pure-managed (or stateless ``pdftoppm``) and can run in parallel
across cores when ``--parallel`` or ``OFDRW_PARALLEL_TESTS=1`` is set.
"""
from concurrent.futures import ThreadPoolExecutor, as_completed
import argparse
import os
from pathlib import Path
import re
import subprocess
import sys
import time

ROOT = Path(__file__).resolve().parents[1]
SLN_PROJECT_RE = re.compile(
    r'^Project\("[^"]+"\)\s*=\s*"([^"]+)",\s*"([^"]+\.csproj)"',
    re.MULTILINE,
)

# Keep LibreOffice and process-timing/socket assemblies isolated from CPU load.
ISOLATED_PROJECTS = frozenset({
    'Ofdrw.Net.Core.Tests',
    'Ofdrw.Net.Packaging.Tests',
    'Ofdrw.Net.Converter.Docx.Tests',
    'Ofdrw.Net.Cli.Tests',
})


def discover_test_projects(sln_path=ROOT / 'Ofdrw.Net.sln'):
    """Return [(name, relative_posix_path)] for every tests/*.csproj in the solution."""
    text = Path(sln_path).read_text(encoding='utf-8-sig')
    projects = []
    for name, raw_path in SLN_PROJECT_RE.findall(text):
        rel = raw_path.replace('\\', '/')
        if rel.startswith('tests/') and name.endswith('.Tests'):
            projects.append((name, rel))
    if not projects:
        raise ValueError(f'No test projects discovered in {sln_path}')
    return projects


def partition_projects(projects):
    """Split discovered test projects into (parallel_bucket, isolated_bucket)."""
    parallel_bucket = [(n, p) for n, p in projects if n not in ISOLATED_PROJECTS]
    isolated_bucket = [(n, p) for n, p in projects if n in ISOLATED_PROJECTS]
    return parallel_bucket, isolated_bucket


def run_project(name, rel_path, *, configuration, no_build, no_restore,
                results_dir, verbosity, env):
    cmd = [
        'dotnet', 'test', str(ROOT / rel_path),
        '-c', configuration,
        '--verbosity', verbosity,
        '--disable-build-servers', '-m:1',
        '/nodeReuse:false', '/p:UseSharedCompilation=false',
        '--nologo',
    ]
    if no_build:
        cmd.append('--no-build')
    if no_restore:
        cmd.append('--no-restore')
    if results_dir is not None:
        cmd.extend([
            '--results-directory', str(results_dir),
            '--logger', f'trx;LogFileName={name}.trx',
        ])
    started = time.monotonic()
    completed = subprocess.run(
        cmd,
        cwd=ROOT,
        env=env,
        text=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        check=False,
    )
    elapsed = time.monotonic() - started
    return name, completed.returncode, elapsed, completed.stdout


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--sln', type=Path, default=ROOT / 'Ofdrw.Net.sln')
    parser.add_argument('--bucket', choices=('all', 'parallel', 'isolated'), default='all')
    parser.add_argument('--configuration', '-c', default='Release')
    parser.add_argument('--no-build', action='store_true')
    parser.add_argument('--no-restore', action='store_true')
    parser.add_argument('--results-directory', type=Path)
    parser.add_argument('--verbosity', default='minimal')
    parser.add_argument('--parallel', action='store_true',
                        help='Run the parallel bucket concurrently across workers')
    parser.add_argument('--max-workers', type=int, default=0,
                        help='Worker count for parallel bucket (0 = auto, up to 4)')
    args = parser.parse_args(argv)

    parallel_enabled = args.parallel or os.environ.get('OFDRW_PARALLEL_TESTS') == '1'
    workers = args.max_workers if args.max_workers > 0 else min(4, os.cpu_count() or 2)
    if not parallel_enabled:
        workers = 1

    projects = discover_test_projects(args.sln)
    parallel_bucket, isolated_bucket = partition_projects(projects)

    results_dir = args.results_directory.resolve() if args.results_directory else None
    if results_dir is not None:
        results_dir.mkdir(parents=True, exist_ok=True)

    env = os.environ.copy()
    env.setdefault('DOTNET_CLI_HOME', str(ROOT / 'artifacts' / 'dotnet-home'))
    env['DOTNET_SKIP_FIRST_TIME_EXPERIENCE'] = '1'
    env['DOTNET_CLI_TELEMETRY_OPTOUT'] = '1'
    Path(env['DOTNET_CLI_HOME']).mkdir(parents=True, exist_ok=True)

    common = dict(
        configuration=args.configuration,
        no_build=args.no_build,
        no_restore=args.no_restore,
        results_dir=results_dir,
        verbosity=args.verbosity,
        env=env,
    )

    total_start = time.monotonic()
    failures = []

    def report(name, code, elapsed, output):
        status = 'PASS' if code == 0 else f'FAIL({code})'
        summary_line = ''
        for line in reversed(output.splitlines()):
            if line.startswith(('Passed!', 'Failed!')):
                summary_line = ' | ' + line.strip()
                break
        print(f'[{status}] {name} ({elapsed:.1f}s){summary_line}', flush=True)
        if code != 0:
            print(f'--- output: {name} ---\n{output}\n--- end: {name} ---', file=sys.stderr, flush=True)
            failures.append(name)

    if args.bucket in ('all', 'parallel') and parallel_bucket:
        print(f'Running {len(parallel_bucket)} parallel-safe test assemblies (workers={workers})...', flush=True)
        if workers <= 1:
            for name, rel in parallel_bucket:
                report(*run_project(name, rel, **common))
        else:
            with ThreadPoolExecutor(max_workers=workers) as pool:
                future_map = {
                    pool.submit(run_project, name, rel, **common): name
                    for name, rel in parallel_bucket
                }
                for future in as_completed(future_map):
                    report(*future.result())

    if args.bucket in ('all', 'isolated') and isolated_bucket:
        print(f'Running {len(isolated_bucket)} isolated test assemblies sequentially...', flush=True)
        for name, rel in isolated_bucket:
            report(*run_project(name, rel, **common))

    total_elapsed = time.monotonic() - total_start
    if failures:
        print(f'Failed {len(failures)} test assembly(ies) in {total_elapsed:.1f}s: {", ".join(failures)}',
              file=sys.stderr, flush=True)
        return 1
    ran = (len(parallel_bucket) if args.bucket in ('all', 'parallel') else 0) + \
          (len(isolated_bucket) if args.bucket in ('all', 'isolated') else 0)
    print(f'All {ran} test assemblies passed in {total_elapsed:.1f}s.', flush=True)
    return 0


if __name__ == '__main__':
    sys.exit(main())
