#!/usr/bin/env python3
"""Tests for lib/fontpack.py (the ArtCraft font pack APK)."""

import hashlib
import io
import sys
import tarfile
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "lib"))

import fontpack  # noqa: E402


class TestFontPack(unittest.TestCase):
    def test_the_pack_holds_the_office_latin_faces_and_symbols_only(self):
        entries = fontpack.parse_sources((ROOT / "fontpack" / "sources.txt").read_text())
        fonts = sorted(name for _, _, pairs in entries for _, name in pairs if name.endswith(".ttf"))
        families = sorted({name.split("-")[0].removesuffix(".ttf") for name in fonts})
        self.assertEqual(
            families,
            ["Caladea", "Carlito", "LiberationMono", "LiberationSans", "LiberationSerif", "NotoSansSymbols", "NotoSansSymbols2"],
        )
        self.assertEqual(len(fonts), 22)
        for sha, url, _ in entries:
            self.assertTrue(url.startswith("https://"), url)

    def test_stage_checks_the_hash_and_splits_fonts_from_licences(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache, assets = Path(tmp) / "cache", Path(tmp) / "assets"
            cache.mkdir()
            font = b"font bytes"
            buf = io.BytesIO()
            with tarfile.open(fileobj=buf, mode="w:gz") as tar:
                for name, data in (("pkg/A-Regular.ttf", b"a"), ("pkg/LICENSE", b"ofl")):
                    info = tarfile.TarInfo(name)
                    info.size = len(data)
                    tar.addfile(info, io.BytesIO(data))
            archive = buf.getvalue()
            font_sha, tar_sha = hashlib.sha256(font).hexdigest(), hashlib.sha256(archive).hexdigest()
            (cache / font_sha).write_bytes(font)
            (cache / tar_sha).write_bytes(archive)
            entries = fontpack.parse_sources(
                f"{font_sha} | https://example.invalid/F.ttf | F-Regular.ttf\n"
                f"{tar_sha} | https://example.invalid/a.tar.gz | A-Regular.ttf, LICENSE=A-OFL.txt\n"
            )
            fontpack.stage(entries, cache, assets)
            self.assertEqual(sorted(p.name for p in (assets / "fonts").iterdir()), ["A-Regular.ttf", "F-Regular.ttf"])
            self.assertEqual((assets / "licenses" / "A-OFL.txt").read_bytes(), b"ofl")

            (cache / font_sha).write_bytes(b"tampered")
            with self.assertRaises(SystemExit):
                fontpack.stage(entries[:1], cache, assets)


    def test_sdk_comes_from_android_home_like_the_other_builds(self):
        # CI's SDK lives at $ANDROID_HOME; the repo's android-sdk/ is only the local fallback.
        from unittest import mock
        with mock.patch.dict("os.environ", {"ANDROID_HOME": "/opt/sdk"}):
            self.assertEqual(fontpack.android_sdk(Path("/repo")), Path("/opt/sdk"))
        with mock.patch.dict("os.environ", {}, clear=True):
            self.assertEqual(fontpack.android_sdk(Path("/repo")), Path("/repo/android-sdk"))


if __name__ == "__main__":
    unittest.main()
