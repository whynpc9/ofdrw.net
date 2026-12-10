import importlib.util
import os
import shutil
import subprocess
import textwrap
from pathlib import Path
import tempfile
import unittest
import zipfile

spec = importlib.util.spec_from_file_location('packages', Path(__file__).parents[1] / 'verify-package-artifacts.py')
packages = importlib.util.module_from_spec(spec)
spec.loader.exec_module(packages)


class PackageArtifactsTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.version = '0.1.0-fixture.1'
        for name in packages.PACKAGES:
            path = self.root / f'{name}.{self.version}.nupkg'
            with zipfile.ZipFile(path, 'w') as archive:
                archive.writestr(name + '.nuspec', f'<package><metadata><id>{name}</id><version>{self.version}</version><license type="expression">MIT</license></metadata></package>')
                for file in ('README.md', 'THIRD-PARTY-NOTICES.md', 'docs/feature-parity.md', 'docs/conversion-contracts.md'):
                    archive.writestr(file, (packages.ROOT / file).read_bytes() if file == 'THIRD-PARTY-NOTICES.md' else 'fixture')
                if name in ('Ofdrw.Net.Core', 'Ofdrw.Net.Cli'):
                    archive.writestr('docs/licenses/MUSL-COPYRIGHT.txt', (packages.ROOT / 'docs/licenses/MUSL-COPYRIGHT.txt').read_bytes())
                if name == 'Ofdrw.Net.Cli':
                    archive.writestr('tools/net10.0/any/Ofdrw.Net.Cli.dll', b'fixture')
                elif name != 'Ofdrw.Net.Converter':
                    for framework in ('netstandard2.0', 'netstandard2.1'):
                        archive.writestr(f'lib/{framework}/{name}.dll', b'fixture')
                        archive.writestr(f'lib/{framework}/{name}.xml', b'<doc />')

    def tearDown(self):
        self.temp.cleanup()

    def test_complete_set_has_fourteen_bound_hashes(self):
        manifest = packages.inspect(self.root, self.version)
        self.assertEqual(14, len(manifest['packages']))
        self.assertTrue(all(len(item['sha256']) == 64 for item in manifest['packages']))

    def test_missing_package_is_rejected(self):
        next(self.root.glob('*.nupkg')).unlink()
        with self.assertRaises(ValueError):
            packages.inspect(self.root, self.version)

    def test_stale_extra_version_is_rejected(self):
        (self.root / 'Ofdrw.Net.Core.0.0.0.nupkg').write_bytes(b'stale')
        with self.assertRaises(ValueError):
            packages.inspect(self.root, self.version)

    def test_altered_artifact_changes_bound_hash(self):
        before = packages.inspect(self.root, self.version)
        with zipfile.ZipFile(next(self.root.glob('*.nupkg')), 'a') as archive:
            archive.writestr('extra.txt', b'tampered')
        self.assertNotEqual(before, packages.inspect(self.root, self.version))

    def test_wrong_sdk_dependency_is_rejected(self):
        self._with_core_dependency('0.0.0')
        with self.assertRaises(ValueError):
            packages.inspect(self.root, self.version)

    def test_minimum_version_sdk_dependency_is_rejected(self):
        self._with_core_dependency(self.version)
        with self.assertRaises(ValueError):
            packages.inspect(self.root, self.version)

    def test_exact_version_sdk_dependency_is_accepted(self):
        self._with_core_dependency(f'[{self.version}]')
        self.assertEqual(14, len(packages.inspect(self.root, self.version)['packages']))

    def test_archival_dependency_on_packaging_is_accepted(self):
        self._with_dependencies('Ofdrw.Net.Archival', 'Ofdrw.Net.Packaging')
        self.assertEqual(14, len(packages.inspect(self.root, self.version)['packages']))

    def test_converter_closure_reaching_archival_is_rejected(self):
        # Converter -> Converter.Docx -> Archival: ordinary consumers must not receive Archival transitively.
        self._with_dependencies('Ofdrw.Net.Converter', 'Ofdrw.Net.Converter.Docx')
        self._with_dependencies('Ofdrw.Net.Converter.Docx', 'Ofdrw.Net.Archival')
        with self.assertRaisesRegex(ValueError, r'Ofdrw.Net.Converter\b.*opt-in.*Ofdrw.Net.Archival'):
            packages.inspect(self.root, self.version)

    def test_archival_dependency_outside_packaging_is_rejected(self):
        self._with_dependencies('Ofdrw.Net.Archival', 'Ofdrw.Net.Packaging', 'Ofdrw.Net.Reader')
        with self.assertRaisesRegex(ValueError, 'Ofdrw.Net.Archival may depend only on'):
            packages.inspect(self.root, self.version)

    def test_medical_dependency_on_archival_is_accepted(self):
        self._with_dependencies('Ofdrw.Net.Archival', 'Ofdrw.Net.Packaging')
        self._with_dependencies('Ofdrw.Net.Medical', 'Ofdrw.Net.Archival')
        self.assertEqual(14, len(packages.inspect(self.root, self.version)['packages']))

    def test_medical_dependency_outside_archival_is_rejected(self):
        self._with_dependencies('Ofdrw.Net.Medical', 'Ofdrw.Net.Archival', 'Ofdrw.Net.Layout')
        with self.assertRaisesRegex(ValueError, 'Ofdrw.Net.Medical may depend only on'):
            packages.inspect(self.root, self.version)

    def test_reader_closure_reaching_medical_is_rejected(self):
        self._with_dependencies('Ofdrw.Net.Reader', 'Ofdrw.Net.Medical')
        with self.assertRaisesRegex(ValueError, r'Ofdrw.Net.Reader\b.*opt-in.*Ofdrw.Net.Medical'):
            packages.inspect(self.root, self.version)

    def _with_core_dependency(self, version_text):
        self._with_dependencies('Ofdrw.Net.Core', 'Ofdrw.Net.Reader', version_text=version_text)

    def _with_dependencies(self, package, *dependencies, version_text=None):
        version_text = version_text or f'[{self.version}]'
        path = self.root / f'{package}.{self.version}.nupkg'
        with zipfile.ZipFile(path) as archive:
            contents = {name: archive.read(name) for name in archive.namelist()}
        items = ''.join(f'<dependency id="{item}" version="{version_text}" />' for item in dependencies)
        contents[f'{package}.nuspec'] = contents[f'{package}.nuspec'].replace(
            b'</metadata>', f'<dependencies>{items}</dependencies></metadata>'.encode())
        with zipfile.ZipFile(path, 'w') as archive:
            for name, data in contents.items(): archive.writestr(name, data)

    def test_missing_license_expression_is_rejected(self):
        path = self.root / f'Ofdrw.Net.Core.{self.version}.nupkg'
        with zipfile.ZipFile(path) as archive:
            contents = {name: archive.read(name) for name in archive.namelist()}
        contents['Ofdrw.Net.Core.nuspec'] = contents['Ofdrw.Net.Core.nuspec'].replace(b'<license type="expression">MIT</license>', b'')
        with zipfile.ZipFile(path, 'w') as archive:
            for name, data in contents.items(): archive.writestr(name, data)
        with self.assertRaisesRegex(ValueError, 'license expression'):
            packages.inspect(self.root, self.version)

    def test_changed_third_party_notice_is_rejected(self):
        path = self.root / f'Ofdrw.Net.Core.{self.version}.nupkg'
        with zipfile.ZipFile(path) as archive:
            contents = {name: archive.read(name) for name in archive.namelist()}
        contents['THIRD-PARTY-NOTICES.md'] = b'outdated'
        with zipfile.ZipFile(path, 'w') as archive:
            for name, data in contents.items(): archive.writestr(name, data)
        with self.assertRaisesRegex(ValueError, 'notices differ'):
            packages.inspect(self.root, self.version)

    def test_missing_musl_copyright_is_rejected_for_core_and_cli(self):
        self._check_musl_copyright_rejection(None, 'Missing docs/licenses/MUSL-COPYRIGHT.txt')

    def test_changed_musl_copyright_is_rejected_for_core_and_cli(self):
        self._check_musl_copyright_rejection(b'truncated or altered copyright', 'musl copyright differs')

    def _check_musl_copyright_rejection(self, replacement, message):
        for package in ('Ofdrw.Net.Core', 'Ofdrw.Net.Cli'):
            with self.subTest(package=package):
                path = self.root / f'{package}.{self.version}.nupkg'
                original = path.read_bytes()
                with zipfile.ZipFile(path) as archive:
                    contents = {name: archive.read(name) for name in archive.namelist()}
                if replacement is None:
                    del contents['docs/licenses/MUSL-COPYRIGHT.txt']
                else:
                    contents['docs/licenses/MUSL-COPYRIGHT.txt'] = replacement
                try:
                    with zipfile.ZipFile(path, 'w') as archive:
                        for name, data in contents.items(): archive.writestr(name, data)
                    with self.assertRaisesRegex(ValueError, message + '.*' + package):
                        packages.inspect(self.root, self.version)
                finally:
                    path.write_bytes(original)

    def test_product_list_failure_does_not_accept_existing_feed(self):
        # This feed is valid before the injected generator failure. It must not
        # be accepted as proof that the present pack operation succeeded.
        self.assertEqual(14, len(packages.inspect(self.root, self.version)['packages']))
        repo = self.root / 'repo'
        scripts = repo / 'scripts'
        scripts.mkdir(parents=True)
        source = Path(__file__).parents[1]
        shutil.copyfile(source / 'run-converter-package-e2e.sh', scripts / 'run-converter-package-e2e.sh')
        marker = self.root / 'validator-ran'
        validator = (source / 'verify-package-artifacts.py').read_text()
        validator += "\nif __name__ != '__main__':\n    raise RuntimeError('injected product list failure')\n"
        validator = validator.replace("if __name__ == '__main__':", "if __name__ == '__main__':\n    Path(" + repr(str(marker)) + ").write_text('called')")
        (scripts / 'verify-package-artifacts.py').write_text(validator)
        tools = self.root / 'tools'
        tools.mkdir()
        dotnet = tools / 'dotnet'
        calls = self.root / 'dotnet-calls'
        dotnet.write_text("#!/usr/bin/env bash\nprintf '%s\\n' \"$*\" >> \"$TASK_CALLS\"\nexit 0\n")
        dotnet.chmod(0o755)
        env = dict(os.environ, PATH=str(tools) + os.pathsep + os.environ['PATH'],
                   TASK_CALLS=str(calls), NUGET_PACKAGES=str(self.root / 'cache'),
                   DOTNET_CLI_HOME=str(self.root / 'dotnet-home'),
                   DOTNET_SKIP_FIRST_TIME_EXPERIENCE='1', DOTNET_CLI_TELEMETRY_OPTOUT='1')
        result = subprocess.run(['bash', str(scripts / 'run-converter-package-e2e.sh'), self.version,
                                 '--packages-dir', str(self.root), '--output-dir', str(self.root / 'output')],
                                env=env, capture_output=True, text=True)
        self.assertNotEqual(0, result.returncode)
        self.assertIn('injected product list failure', result.stderr)
        self.assertFalse(marker.exists(), 'Generator failure must stop before accepting stale packages')
        self.assertEqual(['restore', 'build'], [line.split()[0] for line in calls.read_text().splitlines()])

    def _run_release_pack_step(self, fail_generation, parallel=False):
        workflow = (Path(__file__).parents[2] / '.github/workflows/publish-nuget.yml').read_text()
        step = workflow.split('      - name: Pack SDK packages\n', 1)[1].split('      - name:', 1)[0]
        block = textwrap.dedent(step.split('        run: |\n', 1)[1])
        block = block.replace('${{ env.PACKAGE_VERSION }}', self.version)
        repo = self.root / 'release-repo'
        scripts = repo / 'scripts'
        scripts.mkdir(parents=True, exist_ok=True)
        validator = (Path(__file__).parents[1] / 'verify-package-artifacts.py').read_text()
        if fail_generation:
            validator += "\nif __name__ != '__main__':\n    raise RuntimeError('injected release product list failure')\n"
        (scripts / 'verify-package-artifacts.py').write_text(validator)
        # Preserve a complete old release feed; generator failure must prevent
        # pack/validation/publication despite these apparently usable artifacts.
        feed = repo / 'artifacts/nuget'
        feed.mkdir(parents=True, exist_ok=True)
        for package in self.root.glob('*.nupkg'):
            shutil.copyfile(package, feed / package.name)
        tools = self.root / 'release-tools'
        tools.mkdir(exist_ok=True)
        calls = self.root / ('release-calls-parallel' if parallel else 'release-calls')
        if calls.exists():
            calls.unlink()
        dotnet = tools / 'dotnet'
        dotnet.write_text("#!/usr/bin/env bash\nprintf '%s\\n' \"$*\" >> \"$TASK_CALLS\"\nexit 0\n")
        dotnet.chmod(0o755)
        env = dict(os.environ, PATH=str(tools) + os.pathsep + os.environ['PATH'], TASK_CALLS=str(calls),
                   OFDRW_MSBUILD_PARALLEL='1' if parallel else '0')
        result = subprocess.run(['bash', '-e', '-o', 'pipefail', '-c', block], cwd=repo, env=env, capture_output=True, text=True)
        return result, calls.read_text().splitlines() if calls.exists() else []

    def test_release_pack_step_uses_exact_default_products(self):
        result, calls = self._run_release_pack_step(False)
        self.assertEqual(0, result.returncode, result.stderr)
        self.assertEqual(14, len(calls))
        self.assertEqual([f'pack src/{name}/{name}.csproj' for name in packages.PACKAGES], [' '.join(call.split()[:2]) for call in calls])
        self.assertTrue(all('Crypto.Password' not in call and 'nuget push' not in call for call in calls))
        self.assertTrue(all(f'-p:PackageVersion={self.version}' in call and '-o artifacts/nuget' in call for call in calls))

    def test_release_pack_step_parallel_uses_exact_default_products(self):
        result, calls = self._run_release_pack_step(False, parallel=True)
        self.assertEqual(0, result.returncode, result.stderr)
        self.assertEqual(14, len(calls))
        self.assertEqual(sorted(f'pack src/{name}/{name}.csproj' for name in packages.PACKAGES),
                         sorted(' '.join(call.split()[:2]) for call in calls))
        self.assertTrue(all('Crypto.Password' not in call and 'nuget push' not in call for call in calls))
        self.assertTrue(all(f'-p:PackageVersion={self.version}' in call and '-o artifacts/nuget' in call for call in calls))

    def test_release_list_failure_stops_before_any_pack_or_publish(self):
        result, calls = self._run_release_pack_step(True)
        self.assertNotEqual(0, result.returncode)
        self.assertIn('injected release product list failure', result.stderr)
        self.assertEqual([], calls)


if __name__ == '__main__': unittest.main()
