#!/usr/bin/env python3
"""Unit tests for lib/toolchain.sh."""

import os
from pathlib import Path
import shutil
import tempfile
import subprocess  # nosec B404 - test harness runs trusted local tools, always with shell=False
import unittest

ROOT = Path(__file__).resolve().parent.parent
TOOLCHAIN_SCRIPT = ROOT / "lib" / "toolchain.sh"


class TestToolchain(unittest.TestCase):
    def test_script_exists_and_executable(self):
        self.assertTrue(TOOLCHAIN_SCRIPT.is_file(), f"{TOOLCHAIN_SCRIPT} does not exist")
        self.assertTrue(os.access(TOOLCHAIN_SCRIPT, os.X_OK), f"{TOOLCHAIN_SCRIPT} is not executable")

    def test_bash_syntax(self):
        res = subprocess.run([shutil.which("bash"), "-n", str(TOOLCHAIN_SCRIPT)], capture_output=True, text=True, shell=False)  # nosec B603 -- trusted local tool, argv list, no shell
        self.assertEqual(res.returncode, 0, f"Bash syntax check failed: {res.stderr}")

    def test_release_profile_targets_an_8gb_build_machine(self):
        # Thin LTO over 4 codegen units and two jobs keep WordCraft's peak (5.3 GB) under 8 GB.
        # Strip stays on and debug info off.
        text = TOOLCHAIN_SCRIPT.read_text()
        block = text[text.index("# Compilation profile") : text.index("RELEASE_DEBUG:-false}\"") + len("RELEASE_DEBUG:-false}\"")]
        script = block + '\necho "$CARGO_PROFILE_RELEASE_LTO $CARGO_PROFILE_RELEASE_CODEGEN_UNITS $CARGO_PROFILE_RELEASE_OPT_LEVEL $CARGO_PROFILE_RELEASE_STRIP $CARGO_PROFILE_RELEASE_DEBUG"'
        res = subprocess.run(["/usr/bin/env", "-i", shutil.which("bash"), "-c", script], capture_output=True, text=True, timeout=60, shell=False)  # nosec B603 -- trusted local tool, argv list, no shell
        self.assertEqual(res.stdout.split(), ["thin", "4", "2", "true", "false"], res.stderr)
        for rel in ("lib/build-common.sh", "lib/packaging.sh"):
            self.assertIn('export CARGO_BUILD_JOBS="${CARGO_BUILD_JOBS:-2}"', (ROOT / rel).read_text(), rel)

    def test_ci_builds_use_fat_lto_with_one_codegen_unit(self):
        # GitHub's 16 GB runners can afford what the 8 GB profile avoids (WordCraft reached 12.6 GB
        # locally), and the longer link needs a longer timeout than the old 55 minutes.
        workflow = (ROOT / ".github" / "workflows" / "build.yml").read_text()
        step = workflow[workflow.index("- name: Build ${{ matrix.app }} APK") : workflow.index("run: |", workflow.index("- name: Build ${{ matrix.app }} APK"))]
        # WordCraft's fat-LTO link was killed on the runner (run 50645486470), so it alone uses thin LTO.
        self.assertIn("CARGO_PROFILE_RELEASE_LTO: ${{ matrix.app == 'wordcraft' && 'thin' || 'fat' }}", step)
        self.assertIn('CARGO_PROFILE_RELEASE_CODEGEN_UNITS: "1"', step)
        self.assertIn('CARGO_BUILD_JOBS: "4"', step)
        self.assertIn("timeout-minutes: 170", step)
        self.assertIn("timeout-minutes: 180", workflow)

    def test_wordcraft_alone_is_optimised_for_size(self):
        # Cargo's environment variables can't name a package, so the override goes on the command line.
        packaging = ROOT / "lib" / "packaging.sh"
        def args(app):
            cmd = f'source "{packaging}"; APP={app}; release_profile_args'
            res = subprocess.run([shutil.which("bash"), "-c", cmd], capture_output=True, text=True, timeout=60, shell=False)  # nosec B603 -- trusted local tool, argv list, no shell
            return res.stdout.split()
        self.assertEqual(args("wordcraft"), ["--config", 'profile.release.opt-level="s"',
                                             "--config", "profile.release.package.wordcraft-layout.opt-level=2"])
        self.assertEqual(args("deckcraft"), [])
        text = packaging.read_text()
        self.assertEqual(text.count("build --release $ndk_jobs $(release_profile_args)"), 2)

    def test_needs_saf(self):
        cmd = f'source "{TOOLCHAIN_SCRIPT}" && needs_saf wordcraft && ! needs_saf nonexistent_app_xyz'
        res = subprocess.run([shutil.which("bash"), "-c", cmd], capture_output=True, text=True, shell=False)  # nosec B603 -- trusted local tool, argv list, no shell
        self.assertEqual(res.returncode, 0, f"needs_saf logic check failed: {res.stderr}")

    def test_needs_apk2(self):
        cmd = f'source "{TOOLCHAIN_SCRIPT}" && needs_apk2 wordcraft && ! needs_apk2 nonexistent_app_xyz'
        res = subprocess.run([shutil.which("bash"), "-c", cmd], capture_output=True, text=True, shell=False)  # nosec B603 -- trusted local tool, argv list, no shell
        self.assertEqual(res.returncode, 0, f"needs_apk2 logic check failed: {res.stderr}")

    def test_verify_apk_signature_supports_v3_and_signer1_formats(self):
        with open(TOOLCHAIN_SCRIPT, "r") as fh:
            text = fh.read()
        self.assertIn("Signer #1|V[0-9.]+ Signer:", text)

    def test_ci_builds_the_sharepoint_app_and_font_pack(self):
        # They must carry the apps' key, so the job restores the same keystore before building,
        # and the bundle waits for it and fails a release without them.
        workflow = (ROOT / ".github" / "workflows" / "build.yml").read_text()
        start = workflow.index("\n  build-extras:")
        job = workflow[start : workflow.index("\n  bundle:")]
        self.assertLess(job.index("base64 -d > keys/artcraft-builder.jks"), job.index("bash build-sharepoint.sh"))
        self.assertIn("bash build-fontpack.sh", job)
        self.assertIn("path: output/artcraft-*.apk", job)
        bundle = workflow[workflow.index("\n  bundle:") :]
        self.assertIn("needs: [prepare, build, build-launcher, build-extras]", bundle)
        self.assertIn('EXTRAS_RESULT" != "success"', bundle)

    def test_ci_can_build_the_sharepoint_app_alone(self):
        # "sharepoint" in a dispatch's apps or a commit's [ci: ...] builds the SharePoint app and
        # font pack without any Office app or the launcher.
        workflow = (ROOT / ".github" / "workflows" / "build.yml").read_text()
        script = workflow[workflow.index("python3 - <<'PY'\n") + len("python3 - <<'PY'\n") :]
        script = "\n".join(line[10:] for line in script[: script.index("\n          PY\n")].splitlines())

        def targets(**env):
            with tempfile.TemporaryDirectory() as tmp:
                out = Path(tmp) / "github_output"
                subprocess.run([shutil.which("python3"), "-c", script], env={"GITHUB_OUTPUT": str(out), **env}, check=True, capture_output=True, shell=False)  # nosec B603 -- the workflow's own script, argv list, no shell
                values = dict(line.split("=", 1) for line in out.read_text().splitlines())
            return values["has_apps"], values["build_launcher"], values["build_extras"]

        self.assertEqual(targets(EVENT_NAME="workflow_dispatch", INPUT_APPS="sharepoint", INPUT_LAUNCHER="true"), ("false", "false", "true"))
        self.assertEqual(targets(EVENT_NAME="push", COMMIT_MSG="fix [ci: sharepoint]"), ("false", "false", "true"))
        self.assertEqual(targets(EVENT_NAME="push", COMMIT_MSG="fix [ci: deckcraft]"), ("true", "false", "true"))
        self.assertEqual(targets(EVENT_NAME="push", COMMIT_MSG="docs [ci: none]"), ("false", "false", "false"))
        self.assertIn("if: needs.prepare.outputs.build_extras == 'true'", workflow[workflow.index("\n  build-extras:") :])
        self.assertIn("&& needs.prepare.outputs.build_extras == 'true'\n", workflow[workflow.index("\n  bundle:") :])


if __name__ == "__main__":
    unittest.main()
