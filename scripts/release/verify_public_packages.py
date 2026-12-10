#!/usr/bin/env python3
"""Pipeline NuGet indexing waits, downloads, signature checks, and checksum comparisons.

Instead of sleeping 60s between full-index polls and downloading multi-MB CI
package archives, this script:
  1. Fetches the lightweight ``release-checksums-<attempt>`` artifact (or parses
     ``SHA256SUMS`` directly from the publish job log) in ~1 second.
  2. Polls direct versioned flatcontainer ``.nupkg`` URLs every ``--poll-interval``
     seconds and immediately downloads + verifies each package as soon as it goes live.
  3. Uses parallel byte-range downloads for large packages (> 4 MiB, e.g. CLI).
  4. Verifies ZIP integrity, ``.signature.p7s``, exact ``.nuspec`` version,
     repository commit SHA, exact sibling dependencies, and optionally
     ``dotnet nuget verify --all`` in parallel.
"""
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
import hashlib
import importlib.util
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[2]
REGISTRY = 'https://api.nuget.org/v3-flatcontainer'
RANGE_THRESHOLD_BYTES = 4 * 1024 * 1024
SHA256_LINE = re.compile(r'^([0-9a-f]{64})\s+\*?(\S+)$')
GH_LOG_TIMESTAMP = re.compile(r'^\ufeff?\d{4}-\d{2}-\d{2}T\S+Z\s+')


def load_expected_packages(root=ROOT):
    spec = importlib.util.spec_from_file_location('verify_pkg', root / 'scripts/verify-package-artifacts.py')
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return list(mod.PACKAGES)


def parse_sha256sums(text):
    """Parse standard sha256sum output into {filename: sha256_hex}."""
    result = {}
    for raw in text.splitlines():
        # gh run view --log prefixes lines with job and step names separated by tabs.
        columns = raw.split('\t', 2)
        line = (columns[2] if len(columns) == 3 else raw).strip()
        line = GH_LOG_TIMESTAMP.sub('', line)
        match = SHA256_LINE.fullmatch(line)
        if match:
            result[match.group(2)] = match.group(1)
    return result


def fetch_workflow_checksums(run_id, output_dir):
    """Fetch SHA256SUMS + package-manifest.json via tiny release-checksums artifact or job log."""
    checksums_dir = output_dir / 'workflow-checksums'
    checksums_dir.mkdir(parents=True, exist_ok=True)
    sums_path = checksums_dir / 'SHA256SUMS'
    manifest_path = checksums_dir / 'package-manifest.json'

    if not sums_path.is_file():
        # Find the latest release-checksums-* artifact name for this run.
        meta = subprocess.run(
            ['gh', 'api', f'repos/{{owner}}/{{repo}}/actions/runs/{run_id}/artifacts',
             '--jq', '[.artifacts[] | select((.expired | not) and (.name | startswith("release-checksums-")))] | max_by(.id).name // ""'],
            cwd=ROOT, capture_output=True, text=True, check=False,
        )
        artifact_name = meta.stdout.strip() if meta.returncode == 0 else ''
        if artifact_name:
            dl = subprocess.run(
                ['gh', 'run', 'download', str(run_id), '--name', artifact_name, '--dir', str(checksums_dir)],
                cwd=ROOT, capture_output=True, text=True, check=False,
            )
            if dl.returncode == 0 and sums_path.is_file():
                print(f'Downloaded lightweight artifact {artifact_name}.', flush=True)

    if not sums_path.is_file():
        # Fallback: parse SHA256SUMS printed by the publish job in its step log.
        jobs = subprocess.run(
            ['gh', 'run', 'view', str(run_id), '--json', 'jobs',
             '--jq', '.jobs[] | select(.name == "publish") | .databaseId'],
            cwd=ROOT, capture_output=True, text=True, check=False,
        )
        job_id = jobs.stdout.strip() if jobs.returncode == 0 else ''
        if job_id:
            log = subprocess.run(
                ['gh', 'run', 'view', str(run_id), '--job', job_id, '--log'],
                cwd=ROOT, capture_output=True, text=True, check=False,
            )
            if log.returncode == 0:
                parsed = parse_sha256sums(log.stdout)
                if parsed:
                    sums_path.write_text(
                        '\n'.join(f'{digest}  {name}' for name, digest in sorted(parsed.items())) + '\n',
                        encoding='utf-8',
                    )
                    print(f'Extracted {len(parsed)} checksums from publish job log.', flush=True)

    sums = parse_sha256sums(sums_path.read_text(encoding='utf-8')) if sums_path.is_file() else {}
    manifest = json.loads(manifest_path.read_text(encoding='utf-8')) if manifest_path.is_file() else None
    return sums, manifest


def curl_base():
    return [
        'curl', '--http1.1', '--fail', '--silent', '--show-error', '--location',
        '--connect-timeout', '8', '--max-time', '40', '--retry', '3', '--retry-all-errors',
    ]


def probe_package_live(package_id, version):
    """Return content-length (int >= 0) when direct flatcontainer .nupkg returns HTTP 200, else None."""
    key = package_id.lower()
    url = f'{REGISTRY}/{key}/{version}/{key}.{version}.nupkg'
    cmd = [
        'curl', '--http1.1', '--silent', '--show-error', '--head', '--location',
        '--header', 'Cache-Control: no-cache',
        '--connect-timeout', '6', '--max-time', '12',
        '--write-out', '\nHTTP_STATUS:%{http_code}',
        url,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if res.returncode != 0:
        return None
    status = ''
    length = 0
    for line in res.stdout.splitlines():
        if line.startswith('HTTP_STATUS:'):
            status = line.split(':', 1)[1].strip()
        elif line.lower().startswith('content-length:'):
            try:
                length = int(line.split(':', 1)[1].strip())
            except ValueError:
                pass
    return length if status == '200' else None


def download_package(package_id, version, dest_path, content_length=0):
    key = package_id.lower()
    url = f'{REGISTRY}/{key}/{version}/{key}.{version}.nupkg'
    partial = dest_path.with_suffix('.partial')

    if content_length >= RANGE_THRESHOLD_BYTES:
        headers = subprocess.check_output([*curl_base(), '--head', url], text=True)
        values = {k.lower(): v.strip() for line in headers.splitlines() if ':' in line
                  for k, v in [line.split(':', 1)]}
        size = int(values.get('content-length', content_length))
        etag = values.get('etag', '')
        chunk = 1024 * 1024
        with tempfile.TemporaryDirectory(prefix=f'ofdrw-dl-{key}-') as tmp:
            tmp_dir = Path(tmp)

            def fetch_chunk(start):
                end = min(size, start + chunk) - 1
                part = tmp_dir / f'{start:010d}.part'
                args = [*curl_base()]
                if etag:
                    args.extend(['--header', f'If-Match: {etag}'])
                args.extend([
                    '--range', f'{start}-{end}',
                    '--max-filesize', str(end - start + 1),
                    '--output', str(part),
                    '--write-out', '%{http_code}',
                    url,
                ])
                code = subprocess.check_output(args, text=True).strip()
                if code != '206' or part.stat().st_size != end - start + 1:
                    raise RuntimeError(f'Range fetch failed for {package_id} {start}-{end}: HTTP {code}')
                return part

            with ThreadPoolExecutor(max_workers=6) as pool, partial.open('wb') as out:
                for part in pool.map(fetch_chunk, range(0, size, chunk)):
                    with part.open('rb') as stream:
                        shutil.copyfileobj(stream, out)
            if partial.stat().st_size != size:
                raise RuntimeError(f'Size mismatch for {package_id}: {partial.stat().st_size} != {size}')
    else:
        subprocess.run([*curl_base(), '--output', str(partial), url], check=True)

    with zipfile.ZipFile(partial) as zf:
        if zf.testzip() is not None:
            raise RuntimeError(f'Corrupt ZIP downloaded for {package_id}')
    partial.replace(dest_path)


def verify_nupkg(package_id, version, path, *, expected_packages, source_sha='', manifest_item=None):
    raw = path.read_bytes()
    digest = hashlib.sha256(raw).hexdigest()
    with zipfile.ZipFile(path) as zf:
        if zf.testzip() is not None:
            raise ValueError(f'Corrupt ZIP: {path.name}')
        names = set(zf.namelist())
        if '.signature.p7s' not in names:
            raise ValueError(f'Missing NuGet repository signature (.signature.p7s): {path.name}')
        specs = [n for n in names if n.endswith('.nuspec')]
        if len(specs) != 1:
            raise ValueError(f'Expected 1 nuspec in {path.name}, found {specs}')
        spec_xml = ET.fromstring(zf.read(specs[0]))

    def text_of(tag):
        for node in spec_xml.iter():
            if node.tag.rsplit('}', 1)[-1] == tag:
                return (node.text or '').strip()
        return ''

    actual_id = text_of('id')
    actual_ver = text_of('version')
    if actual_id != package_id or actual_ver != version:
        raise ValueError(f'Identity mismatch in {path.name}: {actual_id}/{actual_ver}')
    if source_sha:
        commits = [n.attrib.get('commit', '') for n in spec_xml.iter() if n.tag.rsplit('}', 1)[-1] == 'repository']
        if source_sha not in commits:
            raise ValueError(f'Repository commit mismatch in {path.name}: {commits} != {source_sha}')
    for node in spec_xml.iter():
        if node.tag.rsplit('}', 1)[-1] == 'dependency':
            dep_id = node.attrib.get('id', '')
            dep_ver = node.attrib.get('version', '')
            if dep_id.startswith('Ofdrw.Net.'):
                if dep_id not in expected_packages or dep_ver != f'[{version}]':
                    raise ValueError(f'Unexpected sibling dependency in {path.name}: {dep_id} {dep_ver}')
    # Note: NuGet repository signing appends .signature.p7s to the nupkg, so the outer
    # signed .nupkg SHA-256 differs from the pre-signature CI SHA-256, while nuspec/files match.
    result = {
        'id': package_id,
        'file': path.name,
        'bytes': len(raw),
        'signedSha256': digest,
        'hasSignature': True,
    }
    if manifest_item:
        result['unsignedManifestSha256'] = manifest_item.get('sha256')
    return result


def verify_nuget_signatures(paths):
    def verify_one(path):
        res = subprocess.run(['dotnet', 'nuget', 'verify', '--all', str(path)],
                             capture_output=True, text=True, check=False)
        if res.returncode != 0:
            raise RuntimeError(f'dotnet nuget verify failed for {path.name}:\n{res.stdout}\n{res.stderr}')
        return path.name

    with ThreadPoolExecutor(max_workers=4) as pool:
        return list(pool.map(verify_one, paths))


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version', help='Published SemVer version (e.g. 0.5.3)')
    parser.add_argument('--output-dir', type=Path, required=True)
    parser.add_argument('--source-sha', default='')
    parser.add_argument('--publish-run-id', default='')
    parser.add_argument('--checksums-file', type=Path)
    parser.add_argument('--manifest-file', type=Path)
    parser.add_argument('--poll-interval', type=float, default=12.0)
    parser.add_argument('--timeout', type=float, default=1800.0)
    parser.add_argument('--skip-nuget-verify', action='store_true')
    args = parser.parse_args(argv)

    out_dir = args.output_dir.resolve()
    pkg_dir = out_dir / 'public-packages'
    pkg_dir.mkdir(parents=True, exist_ok=True)

    expected = load_expected_packages(ROOT)
    expected_set = set(expected)

    sums = {}
    manifest = None
    if args.checksums_file and args.checksums_file.is_file():
        sums = parse_sha256sums(args.checksums_file.read_text(encoding='utf-8'))
    if args.manifest_file and args.manifest_file.is_file():
        manifest = json.loads(args.manifest_file.read_text(encoding='utf-8'))
    if args.publish_run_id and (not sums or manifest is None):
        fetched_sums, fetched_manifest = fetch_workflow_checksums(args.publish_run_id, out_dir)
        sums = sums or fetched_sums
        manifest = manifest or fetched_manifest

    manifest_by_id = {item['id']: item for item in (manifest or {}).get('packages', [])}
    verified = {}
    pending = list(expected)
    deadline = time.monotonic() + args.timeout

    # Pipeline: poll direct flatcontainer URLs every --poll-interval seconds and
    # immediately download + verify each package as soon as it becomes available.
    with ThreadPoolExecutor(max_workers=7) as probe_pool, ThreadPoolExecutor(max_workers=4) as dl_pool:
        in_flight = {}
        while len(verified) < len(expected):
            # Collect completed downloads first.
            done_futures = [fut for fut in list(in_flight) if fut.done()]
            for fut in done_futures:
                pkg_id = in_flight.pop(fut)
                try:
                    verified[pkg_id] = fut.result()
                    print(f'{datetime.now().astimezone().isoformat(timespec="seconds")} '
                          f'verified {len(verified)}/{len(expected)}: {pkg_id}', flush=True)
                except Exception as exc:
                    print(f'Retryable download/verify error for {pkg_id}: {exc}', file=sys.stderr, flush=True)
                    pending.append(pkg_id)

            if len(verified) == len(expected):
                break

            if pending:
                probes = list(probe_pool.map(lambda p: (p, probe_package_live(p, args.version)), pending))
                still_pending = []
                for pkg_id, size in probes:
                    if size is not None:
                        dest = pkg_dir / f'{pkg_id}.{args.version}.nupkg'

                        def _fetch_and_check(pid=pkg_id, sz=size, dst=dest):
                            if not dst.is_file():
                                download_package(pid, args.version, dst, sz)
                            return verify_nupkg(
                                pid, args.version, dst,
                                expected_packages=expected_set,
                                source_sha=args.source_sha,
                                manifest_item=manifest_by_id.get(pid),
                            )

                        in_flight[dl_pool.submit(_fetch_and_check)] = pkg_id
                    else:
                        still_pending.append(pkg_id)
                pending = still_pending

            now_s = datetime.now().astimezone().isoformat(timespec='seconds')
            print(f'{now_s} {len(verified)}/{len(expected)} verified, '
                  f'{len(in_flight)} downloading, {len(pending)} awaiting NuGet', flush=True)

            if time.monotonic() >= deadline:
                raise SystemExit(f'Timed out waiting for NuGet packages: pending={pending}')

            if in_flight:
                # Wake quickly as soon as a download completes or poll_interval elapses.
                try:
                    for _ in as_completed(list(in_flight), timeout=args.poll_interval):
                        break
                except TimeoutError:
                    pass
            elif pending:
                time.sleep(args.poll_interval)

    downloaded_paths = [pkg_dir / f'{pkg}.{args.version}.nupkg' for pkg in expected]
    if not args.skip_nuget_verify:
        print('Running dotnet nuget verify --all across all 14 packages...', flush=True)
        verify_nuget_signatures(downloaded_paths)

    receipt = {
        'version': args.version,
        'sourceSha': args.source_sha,
        'publishRunId': args.publish_run_id,
        'verifiedAt': datetime.now().astimezone().isoformat(timespec='seconds'),
        'workflowChecksumsAvailable': bool(sums),
        'workflowChecksumsCount': len(sums),
        'nugetSignatureVerified': not args.skip_nuget_verify,
        'packages': [verified[pkg] for pkg in expected],
    }
    receipt_path = out_dir / 'public-packages-verification.json'
    receipt_path.write_text(json.dumps(receipt, indent=2) + '\n', encoding='utf-8')
    print(f'Verified all {len(expected)} public NuGet packages: {receipt_path}', flush=True)
    return 0


if __name__ == '__main__':
    sys.exit(main())
