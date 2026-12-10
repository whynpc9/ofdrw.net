#!/usr/bin/env python3
"""Generate and validate docs/validation/releases/<version>-acceptance.json."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[2]
SAMPLE_DOCX = Path('e2e/Ofdrw.Net.Converter.Docx.E2E/testdata/generated-layout.docx')


def sha256_file(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


def build_record(
    *,
    version,
    source_fingerprint,
    sample_path,
    native_ofd,
    native_pdf,
    default_ofd,
    default_pdf,
    reviewer,
    reviewed_at,
    environment='',
    notes='',
    extra_fields=None,
):
    record = {
        'status': 'accepted',
        'package_version': version,
        'source_fingerprint': source_fingerprint,
        'sample': SAMPLE_DOCX.as_posix(),
        'sample_sha256': sha256_file(sample_path),
        'conversion_mode': 'native',
        'view_chain': 'DOCX -> native OFD -> PDF -> macOS Preview',
        'native_ofd_sha256': sha256_file(native_ofd),
        'preview_pdf_sha256': sha256_file(native_pdf),
        'checked_pages': [1, 2],
        'default_conversion_mode': 'default',
        'default_view_chain': 'DOCX -> default OFD -> PDF -> macOS Preview',
        'default_ofd_sha256': sha256_file(default_ofd),
        'default_preview_pdf_sha256': sha256_file(default_pdf),
        'default_checked_pages': [1, 2],
        'reviewer': reviewer,
        'reviewed_at': reviewed_at,
        'open_findings': [],
    }
    if environment:
        record['environment'] = environment
    if notes:
        record['notes'] = notes
    if extra_fields:
        record.update(extra_fields)
    return record


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version', help='Target SemVer release version (e.g. 0.5.3)')
    parser.add_argument('--native-ofd', type=Path, required=True)
    parser.add_argument('--native-pdf', type=Path, required=True)
    parser.add_argument('--default-ofd', type=Path, required=True)
    parser.add_argument('--default-pdf', type=Path, required=True)
    parser.add_argument('--reviewer', required=True)
    parser.add_argument('--reviewed-at', default=datetime.now().astimezone().isoformat(timespec='seconds'))
    parser.add_argument('--environment', default='')
    parser.add_argument('--notes', default='')
    parser.add_argument('--extra-json', type=Path,
                        help='Optional JSON file whose top-level fields are merged (e.g. release_profile, known_limitations)')
    parser.add_argument('--output', type=Path,
                        help='Output JSON path (defaults to docs/validation/releases/<version>-acceptance.json)')
    parser.add_argument('--skip-verify', action='store_true',
                        help='Skip calling scripts/verify-preview-record.py after writing')
    args = parser.parse_args(argv)

    fp = subprocess.check_output(
        [sys.executable, str(ROOT / 'scripts/verify-preview-record.py'), '--print-fingerprint', args.version],
        cwd=ROOT,
        text=True,
    ).strip()
    extra = json.loads(args.extra_json.read_text(encoding='utf-8')) if args.extra_json else None
    record = build_record(
        version=args.version,
        source_fingerprint=fp,
        sample_path=ROOT / SAMPLE_DOCX,
        native_ofd=args.native_ofd,
        native_pdf=args.native_pdf,
        default_ofd=args.default_ofd,
        default_pdf=args.default_pdf,
        reviewer=args.reviewer,
        reviewed_at=args.reviewed_at,
        environment=args.environment,
        notes=args.notes,
        extra_fields=extra,
    )
    destination = args.output or (ROOT / 'docs/validation/releases' / f'{args.version}-acceptance.json')
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(json.dumps(record, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(f'Wrote Preview acceptance record: {destination}')

    if not args.skip_verify:
        subprocess.run(
            [sys.executable, str(ROOT / 'scripts/verify-preview-record.py'), args.version],
            cwd=ROOT,
            check=True,
        )
    return 0


if __name__ == '__main__':
    sys.exit(main())
