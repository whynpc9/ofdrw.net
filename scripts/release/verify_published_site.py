#!/usr/bin/env python3
"""Verify the deployed GitHub Pages documentation site and Pagefind search."""
import argparse
from concurrent.futures import ThreadPoolExecutor
from html.parser import HTMLParser
import json
from pathlib import Path
import subprocess
import sys

SCRIPT_DIR = Path(__file__).resolve().parent


class TextParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.fragments = []

    def handle_data(self, data):
        self.fragments.append(data)


def plain_text(html):
    parser = TextParser()
    parser.feed(html)
    return ' '.join(''.join(parser.fragments).split())


def release_slug(version):
    return version.replace('.', '')


def verify_pages(content, *, version, release_commit, publish_run_id=''):
    slug = release_slug(version)
    home = plain_text(content['home.html'])
    release = plain_text(content['release.html'])
    install = plain_text(content['installation.html'])

    if f'当前公开版本为 {version}' not in home and version not in home:
        raise AssertionError(f'Homepage does not show version {version}')
    if release_commit and release_commit not in release:
        raise AssertionError(f'Release page does not contain release commit {release_commit}')
    if publish_run_id and publish_run_id not in content['release.html']:
        raise AssertionError(f'Release page does not contain publish run id {publish_run_id}')
    for package in ('Ofdrw.Net.Converter', 'Ofdrw.Net.Archival', 'Ofdrw.Net.Medical'):
        expected_cmd = f'dotnet add package {package} --version {version}'
        if expected_cmd not in install:
            raise AssertionError(f'Installation page missing {expected_cmd!r}')
    cli_cmd = f'dotnet tool install --global Ofdrw.Net.Cli --version {version}'
    if cli_cmd not in install:
        raise AssertionError(f'Installation page missing {cli_cmd!r}')
    for name in ('home.html', 'installation.html', 'release.html'):
        if f'/ofdrw.net/releases/{slug}/' not in content[name]:
            raise AssertionError(f'{name} navigation missing /ofdrw.net/releases/{slug}/')
    index = json.loads(content['pagefind-entry.json'])
    if index.get('languages', {}).get('zh-cn', {}).get('page_count', 0) < 50:
        raise AssertionError(f'Unexpected Pagefind page count: {index}')
    if 'createInstance' not in content['pagefind.js']:
        raise AssertionError('pagefind.js missing createInstance')


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version', help='Published SemVer version (e.g. 0.5.3)')
    parser.add_argument('--docs-commit', required=True)
    parser.add_argument('--release-commit', required=True)
    parser.add_argument('--publish-run-id', default='')
    parser.add_argument('--output-dir', type=Path, required=True)
    parser.add_argument('--site-url', default='https://whynpc9.github.io/ofdrw.net')
    parser.add_argument('--search-check', action='append', default=[],
                        help='Extra Pagefind check formatted as term=expectedUrlSuffix')
    parser.add_argument('--skip-pagefind', action='store_true')
    args = parser.parse_args(argv)

    slug = release_slug(args.version)
    pages_dir = args.output_dir.resolve()
    pages_dir.mkdir(parents=True, exist_ok=True)
    site = args.site_url.rstrip('/')
    items = {
        'home.html': '/',
        'installation.html': '/getting-started/installation/',
        'release.html': f'/releases/{slug}/',
        'pagefind.js': '/pagefind/pagefind.js',
        'pagefind-entry.json': '/pagefind/pagefind-entry.json',
    }

    def fetch(item):
        filename, route = item
        dest = pages_dir / filename
        subprocess.run(
            ['curl', '-4', '--http1.1', '--tls-max', '1.2', '--fail', '--silent', '--show-error',
             '--location', '--compressed', '--connect-timeout', '8', '--max-time', '20',
             '--retry', '3', '--retry-all-errors',
             '--output', str(dest), f'{site}{route}?ref={args.docs_commit}'],
            check=True,
        )
        return filename, dest.read_text(encoding='utf-8')

    with ThreadPoolExecutor(max_workers=5) as pool:
        content = dict(pool.map(fetch, items.items()))

    verify_pages(
        content,
        version=args.version,
        release_commit=args.release_commit,
        publish_run_id=args.publish_run_id,
    )
    if not args.skip_pagefind:
        subprocess.run(
            ['node', str(SCRIPT_DIR / 'verify-pagefind.mjs'), 'online', str(pages_dir),
             args.version, *args.search_check],
            check=True,
        )
    print(f'Docs {args.docs_commit}: public home, release notes, installation, navigation and Pagefind verified.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
