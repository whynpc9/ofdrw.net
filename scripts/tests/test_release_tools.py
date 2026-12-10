import importlib.util
from pathlib import Path
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

SCRIPTS = Path(__file__).parents[1]
ROOT = SCRIPTS.parent


def load_script(name, rel_path):
    spec = importlib.util.spec_from_file_location(name, SCRIPTS / rel_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class SolutionTestRunnerTests(unittest.TestCase):
    def test_discovers_and_partitions_all_solution_test_projects(self):
        runner = load_script('run_solution_tests', 'run-solution-tests.py')
        projects = runner.discover_test_projects(ROOT / 'Ofdrw.Net.sln')
        names = [name for name, _ in projects]
        self.assertGreaterEqual(len(projects), 13)
        self.assertEqual(len(names), len(set(names)))
        parallel_bucket, isolated_bucket = runner.partition_projects(projects)
        self.assertEqual(set(names), {n for n, _ in parallel_bucket} | {n for n, _ in isolated_bucket})
        self.assertEqual(set(), {n for n, _ in parallel_bucket} & {n for n, _ in isolated_bucket})
        for required_isolated in (
            'Ofdrw.Net.Core.Tests',
            'Ofdrw.Net.Packaging.Tests',
            'Ofdrw.Net.Converter.Docx.Tests',
            'Ofdrw.Net.Cli.Tests',
        ):
            self.assertIn(required_isolated, {n for n, _ in isolated_bucket})
        for required_parallel in (
            'Ofdrw.Net.Converter.Pdf.Tests',
            'Ofdrw.Net.Converter.Pdf.Vector.Tests',
            'Ofdrw.Net.Crypto.Password.Tests',
            'Ofdrw.Net.Layout.Tests',
        ):
            self.assertIn(required_parallel, {n for n, _ in parallel_bucket})


class ReleasePreflightTests(unittest.TestCase):
    def test_current_release_tree_passes_version_consistency(self):
        preflight = load_script('release_preflight', 'release/preflight.py')
        props = ET.parse(ROOT / 'Directory.Build.props')
        prefix = props.findtext('PropertyGroup/VersionPrefix')
        suffix = props.findtext('PropertyGroup/VersionSuffix')
        version = f'{prefix}-{suffix}' if suffix else prefix
        errors = preflight.check_candidate(version, ROOT, check_storage=False)
        self.assertEqual([], errors)

    def test_mismatched_version_reports_all_stale_files(self):
        preflight = load_script('release_preflight', 'release/preflight.py')
        errors = preflight.check_candidate('9.9.9', ROOT, check_storage=False)
        joined = '\n'.join(errors)
        self.assertIn('Directory.Build.props', joined)
        self.assertIn('.github/workflows/ci.yml', joined)
        self.assertIn('README.md', joined)
        self.assertIn('scripts/ci-plan.py', joined)


class ReleasePostPublishTests(unittest.TestCase):
    def test_parse_sha256sums_handles_plain_and_gh_log_lines(self):
        verifier = load_script('verify_public_packages', 'release/verify_public_packages.py')
        d1 = 'a' * 64
        d2 = 'b' * 64
        d3 = 'c' * 64
        sample = (
            f'2026-12-09T08:23:25.1234567Z {d1}  Ofdrw.Net.Core.0.5.2.nupkg\n'
            f'{d2}\t*Ofdrw.Net.Cli.0.5.2.nupkg\n'
            f'publish\tVerify checksums\t2026-12-09T08:23:25.1234567Z {d3}  Ofdrw.Net.Layout.0.5.2.nupkg\n'
            'unrelated log line\n'
        )
        parsed = verifier.parse_sha256sums(sample)
        self.assertEqual({
            'Ofdrw.Net.Core.0.5.2.nupkg': d1,
            'Ofdrw.Net.Cli.0.5.2.nupkg': d2,
            'Ofdrw.Net.Layout.0.5.2.nupkg': d3,
        }, parsed)

    def test_verify_nupkg_checks_signature_version_commit_and_deps(self):
        verifier = load_script('verify_public_packages', 'release/verify_public_packages.py')
        nuspec = (
            '<?xml version="1.0" encoding="utf-8"?>'
            '<package xmlns="http://schemas.microsoft.com/packaging/2013/05/nuspec.xsd">'
            '<metadata>'
            '<id>Ofdrw.Net.Layout</id>'
            '<version>0.5.2</version>'
            '<repository type="git" commit="c4859d0d684fd5d3a96d98334c62edbe5639e2a3" />'
            '<dependencies><group targetFramework="net10.0">'
            '<dependency id="Ofdrw.Net.Core" version="[0.5.2]" />'
            '</group></dependencies>'
            '</metadata></package>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            pkg = Path(tmp) / 'Ofdrw.Net.Layout.0.5.2.nupkg'
            with zipfile.ZipFile(pkg, 'w') as zf:
                zf.writestr('Ofdrw.Net.Layout.nuspec', nuspec)
                zf.writestr('.signature.p7s', b'sig')
            info = verifier.verify_nupkg(
                'Ofdrw.Net.Layout', '0.5.2', pkg,
                expected_packages={'Ofdrw.Net.Core', 'Ofdrw.Net.Layout'},
                source_sha='c4859d0d684fd5d3a96d98334c62edbe5639e2a3',
            )
            self.assertEqual('Ofdrw.Net.Layout', info['id'])
            self.assertTrue(info['hasSignature'])

            with self.assertRaisesRegex(ValueError, 'commit mismatch'):
                verifier.verify_nupkg(
                    'Ofdrw.Net.Layout', '0.5.2', pkg,
                    expected_packages={'Ofdrw.Net.Core', 'Ofdrw.Net.Layout'},
                    source_sha='0' * 40,
                )

    def test_verify_published_site_accepts_expected_pages(self):
        site = load_script('verify_published_site', 'release/verify_published_site.py')
        content = {
            'home.html': '<html><a href="/ofdrw.net/releases/052/">0.5.2</a>当前公开版本为 0.5.2</html>',
            'installation.html': (
                '<html><a href="/ofdrw.net/releases/052/">0.5.2</a>'
                'dotnet add package Ofdrw.Net.Converter --version 0.5.2 '
                'dotnet add package Ofdrw.Net.Archival --version 0.5.2 '
                'dotnet add package Ofdrw.Net.Medical --version 0.5.2 '
                'dotnet tool install --global Ofdrw.Net.Cli --version 0.5.2</html>'
            ),
            'release.html': '<html><a href="/ofdrw.net/releases/052/">0.5.2</a> c4859d0d run 48259084804</html>',
            'pagefind.js': 'export function createInstance() {}',
            'pagefind-entry.json': '{"languages":{"zh-cn":{"page_count":57}}}',
        }
        site.verify_pages(content, version='0.5.2', release_commit='c4859d0d', publish_run_id='48259084804')


if __name__ == '__main__':
    unittest.main()
