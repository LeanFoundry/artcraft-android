#!/usr/bin/env python3
"""Writes the Gradle project of the ArtCraft SharePoint app (com.artcraft.sharepoint).

The app is Java only: sharepoint/ holds its manifest, Java and resources, and this copies them
into BUILD_DIR next to a Gradle project from android_project.py, so build-sharepoint.sh can run
Gradle there.

Usage: sharepoint_app.py ROOT BUILD_DIR
"""

import shutil
import stat
import sys
from pathlib import Path

import android_project

PACKAGE = "com.artcraft.sharepoint"
VERSION = "1.0.0"
MIN_SDK = 28
TARGET_SDK = 35
# MSAL; its common library pulls display-mask from Microsoft's Duo SDK feed.
DEPENDENCIES = ["com.microsoft.identity.client:msal:8.7.1"]
MAVEN_REPOSITORIES = ["https://pkgs.dev.azure.com/MicrosoftDeviceSDK/DuoSDK-Public/_packaging/Duo-SDK-Feed/maven/v1"]


def main(argv):
    if len(argv) != 3:
        raise SystemExit(__doc__)
    root, build_dir = Path(argv[1]), Path(argv[2])
    shutil.rmtree(build_dir, ignore_errors=True)
    shutil.copytree(root / "sharepoint", build_dir)
    gradle_dir = build_dir / "android"
    gradle_dir.mkdir()
    (gradle_dir / "settings.gradle").write_text(android_project.settings_gradle("sharepoint", MAVEN_REPOSITORIES))
    (gradle_dir / "build.gradle").write_text(
        android_project.build_gradle(
            PACKAGE, MIN_SDK, TARGET_SDK, android_project.version_code(VERSION), VERSION,
            root=root, dependencies=DEPENDENCIES, native=False,
        )
    )
    (gradle_dir / "gradle.properties").write_text(android_project.GRADLE_PROPERTIES)
    shutil.copytree(root / "templates" / "gradle", gradle_dir, dirs_exist_ok=True)
    gradlew = gradle_dir / "gradlew"
    gradlew.chmod(gradlew.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
    print(VERSION)


if __name__ == "__main__":
    main(sys.argv)
