#!/usr/bin/env bash
# Build the ArtCraft SharePoint app (com.artcraft.sharepoint) into output/artcraft-sharepoint-<version>.apk.
# Sign it with a private key whose hash is registered on the tenant's Entra app (ARTCRAFT_KEYSTORE_FILE,
# ARTCRAFT_KEYSTORE_PASSWORD_FILE, ARTCRAFT_KEY_ALIAS, as for build.sh); the ArtCraft apps only
# commit saves to it when they are signed with the same key.
set -Eeuo pipefail
ROOT="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
MODE=release
say() { echo "==> $2"; }
fail() { echo "ERROR: $*" >&2; exit 1; }
source "$ROOT/lib/toolchain.sh"
source "$ROOT/lib/signing.sh"
export ANDROID_HOME="${ANDROID_HOME:-$ROOT/android-sdk}" ANDROID_SDK_ROOT="${ANDROID_HOME:-$ROOT/android-sdk}"
export PATH="$ANDROID_HOME/build-tools/$(ls "$ANDROID_HOME/build-tools" | sort -V | tail -n1):$PATH"
prepare_signing_key
jdk="$(find_gradle_jdk || bootstrap_gradle_jdk)"
build_dir="$ROOT/build/sharepoint"
version="$(python3 "$ROOT/lib/sharepoint_app.py" "$ROOT" "$build_dir")"
(
    cd "$build_dir/android"
    JAVA_HOME="$jdk" ARTCRAFT_KEYSTORE="$KEY" ARTCRAFT_KEYSTORE_PASSWORD="$KEY_PASSWORD" \
        ARTCRAFT_KEY_ALIAS="$KEY_ALIAS" ARTCRAFT_KEY_PASSWORD="$KEY_PASSWORD" \
        ./gradlew --console=plain assembleRelease
)
out="$ROOT/output/artcraft-sharepoint-$version.apk"
mkdir -p "$ROOT/output"
built="$(find "$build_dir/android/build/outputs/apk/release" -maxdepth 1 -name '*.apk' ! -name '*-unsigned.apk' | head -n1)"
[[ -n "$built" ]] || fail "Gradle built no signed APK under $build_dir/android/build/outputs/apk/release"
cp -f "$built" "$out"
verify_apk_signature "$out"
echo "APK: $out ($(du -h "$out" | awk '{print $1}'))"
