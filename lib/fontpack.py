#!/usr/bin/env python3
"""Builds the ArtCraft font pack APK (com.artcraft.fonts) from fontpack/.

Downloads every font in fontpack/sources.txt (cached in .cache/fontpack, checked against its
pinned SHA-256), puts the fonts in assets/fonts and the licences in assets/licenses, then links,
aligns and signs an assets-only APK with the SDK's aapt2, zipalign and apksigner.

Usage: fontpack.py ROOT KEYSTORE PASSWORD_FILE ALIAS
"""

import hashlib
import os
import re
import shutil
import subprocess  # nosec B404 - runs the SDK's build tools with argv lists, never a shell
import sys
import tarfile
import urllib.request
from pathlib import Path


def parse_sources(text):
    """`(sha256, url, [(member, name)])` per line; `member` is None for a plain download."""
    entries = []
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = [p.strip() for p in line.split(" | ")]
        if len(parts) != 3 or not re.fullmatch(r"[0-9a-f]{64}", parts[0]):
            raise SystemExit(f"malformed fontpack/sources.txt line: {line}")
        sha, url, files = parts
        names = [f.strip() for f in files.split(",") if f.strip()]
        if url.endswith(".tar.gz"):
            pairs = [tuple(n.split("=", 1)) if "=" in n else (n, n) for n in names]
        elif len(names) == 1:
            pairs = [(None, names[0])]
        else:
            raise SystemExit(f"a plain download names exactly one file: {line}")
        entries.append((sha, url, pairs))
    return entries


def fetch(url, sha, cache):
    """The download's bytes, from the cache or the network; refuses any other content."""
    cached = cache / sha
    if cached.is_file():
        data = cached.read_bytes()
    else:
        if not url.startswith("https://"):
            raise SystemExit(f"refusing a non-https font source: {url}")
        with urllib.request.urlopen(url, timeout=120) as response:  # nosec B310 - https only, checked above
            data = response.read()
    actual = hashlib.sha256(data).hexdigest()
    if actual != sha:
        raise SystemExit(f"{url}: SHA-256 {actual}, expected {sha}")
    cache.mkdir(parents=True, exist_ok=True)
    cached.write_bytes(data)
    return data


def stage(entries, cache, assets):
    """Writes every file into `assets/fonts` (fonts) or `assets/licenses` (everything else)."""
    for sha, url, pairs in entries:
        data = fetch(url, sha, cache)
        tar = None
        if pairs[0][0] is not None:
            archive = cache / f"{sha}.tar.gz"
            archive.write_bytes(data)
            tar = tarfile.open(archive)
        for member, name in pairs:
            if tar is not None:
                found = [m for m in tar.getmembers() if m.isfile() and Path(m.name).name == member]
                if len(found) != 1:
                    raise SystemExit(f"{url}: expected one {member}, found {len(found)}")
                content = tar.extractfile(found[0]).read()
            else:
                content = data
            folder = "fonts" if name.lower().endswith((".ttf", ".otf")) else "licenses"
            (assets / folder).mkdir(parents=True, exist_ok=True)
            (assets / folder / name).write_bytes(content)
        if tar is not None:
            tar.close()


def android_sdk(root):
    """$ANDROID_HOME as build-sharepoint.sh uses it; the repo's android-sdk/ when unset."""
    return Path(os.environ.get("ANDROID_HOME") or root / "android-sdk")


def main(argv):
    if len(argv) != 5:
        raise SystemExit(__doc__)
    root, keystore, password_file, alias = Path(argv[1]), argv[2], argv[3], argv[4]
    sdk = android_sdk(root)
    tools = sorted((sdk / "build-tools").iterdir())[-1]
    android_jar = sorted((sdk / "platforms").iterdir())[-1] / "android.jar"
    manifest = root / "fontpack" / "AndroidManifest.xml"
    version = re.search(r'android:versionName="([^"]+)"', manifest.read_text()).group(1)

    work = root / "build" / "fontpack"
    shutil.rmtree(work, ignore_errors=True)
    assets = work / "assets"
    stage(parse_sources((root / "fontpack" / "sources.txt").read_text()), root / ".cache" / "fontpack", assets)

    unaligned, aligned = work / "unaligned.apk", work / "aligned.apk"
    out = root / "output" / f"artcraft-fonts-{version}.apk"
    out.parent.mkdir(exist_ok=True)
    run = lambda *cmd: subprocess.run([str(c) for c in cmd], check=True, shell=False)  # nosec B603 - SDK tools, argv list
    run(tools / "aapt2", "link", "-o", unaligned, "--manifest", manifest, "-I", android_jar, "-A", assets)
    run(tools / "zipalign", "-p", "-f", "4", unaligned, aligned)
    run(tools / "apksigner", "sign", "--ks", keystore, "--ks-pass", f"file:{password_file}",
        "--ks-key-alias", alias, "--out", out, aligned)
    run(tools / "apksigner", "verify", out)
    fonts = sorted(p.name for p in (assets / "fonts").iterdir())
    print(f"{out} ({out.stat().st_size // 1024} KB, {len(fonts)} fonts)")


if __name__ == "__main__":
    main(sys.argv)
