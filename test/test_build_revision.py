#!/usr/bin/env python3
"""Tests for lib/build_revision.py (the local build revision of release builds)."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "lib"))

import android_project  # noqa: E402
import build_revision  # noqa: E402


class TestBuildRevision(unittest.TestCase):
    def test_counts_successful_builds_and_restarts_on_a_new_upstream_version(self):
        with tempfile.TemporaryDirectory() as tmp:
            file = Path(tmp) / "build-revisions" / "wordcraft"
            self.assertEqual(build_revision.next_version(file, "0.21.0"), "0.21.0.1")
            # A failed build records nothing: the next one gets the same revision.
            self.assertEqual(build_revision.next_version(file, "0.21.0"), "0.21.0.1")
            build_revision.record(file, "0.21.0.1")
            self.assertEqual(build_revision.next_version(file, "0.21.0"), "0.21.0.2")
            build_revision.record(file, "0.21.0.2")
            self.assertEqual(build_revision.next_version(file, "0.21.1"), "0.21.1.1")
            build_revision.record(file, "0.21.1.1")
            self.assertEqual(file.read_text(), "0.21.1 1\n")
            # Each one installs over the one before.
            codes = [android_project.version_code(v) for v in ("0.21.0.1", "0.21.0.2", "0.21.1.1")]
            self.assertEqual(codes, sorted(codes))

    def test_pre_releases_get_no_revision(self):
        with tempfile.TemporaryDirectory() as tmp:
            file = Path(tmp) / "app"
            self.assertEqual(build_revision.next_version(file, "0.45.0-rc.4"), "0.45.0-rc.4")
            build_revision.record(file, "0.45.0-rc.4")
            self.assertFalse(file.exists())

    def test_only_local_release_builds_get_a_revision(self):
        text = (ROOT / "lib" / "build-common.sh").read_text()
        start = text.index("# Local release builds get a build revision")
        block = text[start : text.index("\nfi\n", start) + 4]
        with tempfile.TemporaryDirectory() as tmp:
            def version(mode, ci):
                env = {"PATH": "/usr/bin:/bin", "ROOT": str(ROOT), "APP": "wordcraft", "MODE": mode, "APP_VERSION": "0.21.0"}
                if ci:
                    env["CI"] = "true"
                script = block.replace('"$ROOT/local/build-revisions/$APP"', f'"{tmp}/$APP"') + '\necho "$APP_VERSION"'
                res = subprocess.run(["bash", "-c", script], env=env, capture_output=True, text=True, timeout=60)
                return res.stdout.strip() or res.stderr
            self.assertEqual(version("release", False), "0.21.0.1")
            self.assertEqual(version("debug", False), "0.21.0")
            self.assertEqual(version("release", True), "0.21.0")
        self.assertIn('build_revision.py" record "$BUILD_REVISION_FILE" "$APP_VERSION"', (ROOT / "lib" / "packaging.sh").read_text())


if __name__ == "__main__":
    unittest.main()
