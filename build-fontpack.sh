#!/usr/bin/env bash
# Build the optional ArtCraft font pack (com.artcraft.fonts) into output/artcraft-fonts-<version>.apk.
# Sign it with the same key as the apps (ARTCRAFT_KEYSTORE_FILE, ARTCRAFT_KEYSTORE_PASSWORD_FILE,
# ARTCRAFT_KEY_ALIAS, as for build.sh): an app only uses a pack signed with its own key.
set -Eeuo pipefail
ROOT="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
MODE=release
say() { echo "==> $2"; }
fail() { echo "ERROR: $*" >&2; exit 1; }
source "$ROOT/lib/signing.sh"
prepare_signing_key
exec python3 "$ROOT/lib/fontpack.py" "$ROOT" "$KEY" "$KEY_PASSWORD_FILE" "$KEY_ALIAS"
