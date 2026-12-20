# ArtCraft Android: LeanFoundry fork

This is a fork of [MostafaXS1/artcraft-android](https://github.com/MostafaXS1/artcraft-android), the unofficial Android port of the [ArtCraft](https://getartcraft.com/) apps. It adds SharePoint, a shared font pack and smaller Office apps (DeckCraft, GridCraft, WordCraft). Everything else follows upstream: see the **[upstream README](UPSTREAM-README.md)** for the apps, the build targets and the FAQ.

Website: **https://leanfoundry.github.io/artcraft-android/**

Neither this fork nor upstream is affiliated with, or endorsed by, ArtCraft / Storytold or Microsoft.

## What the fork adds

### SharePoint in the system file picker

**ArtCraft SharePoint** (`com.artcraft.sharepoint`) is a separate, optional app. It adds SharePoint sites and libraries to Android's file picker, so any ArtCraft app can open a SharePoint file and save it back.

- The SharePoint root has three folders, as on SharePoint's Sites page: Favorites (followed sites), Recent sites and All sites. Android's own "Recent" picker view lists only on-device files, so SharePoint files don't appear there.
- Sign-in uses Microsoft's MSAL, so the tenant's own sign-in rules (MFA, Conditional Access) apply. Files move through Microsoft Graph (`Files.ReadWrite.All`, `Sites.Read.All`).
- Office "Open in app" links work: `ms-powerpoint:` opens DeckCraft, `ms-word:` WordCraft and `ms-excel:` GridCraft. So do shared SharePoint links and the account screen's "Open copied link".
- A save is refused if the file changed on SharePoint since it was opened. The app then offers to overwrite the file, once per opened copy.
- Local copies are deleted at sign-out, and so are synced copies untouched for 7 days.
- There is no live co-editing: every save uploads a new version of the whole file.
- The Office apps carry no MSAL and no tenant. Only the SharePoint app signs in, and it saves for apps signed with the same key.

One APK serves any tenant. It reads the tenant's Entra app registration from `/storage/emulated/0/ArtCraft/SharePoint/com.artcraft.sharepoint.json`:

```json
{ "client_id": "<Entra application ID>", "tenant_id": "<Entra tenant ID>" }
```

The tenant admin registers an Android platform for package `com.artcraft.sharepoint`, with the signature hash of the key that signed the APK, and grants the two Graph permissions.

### Font pack

**ArtCraft Fonts** (`com.artcraft.fonts`) is an optional APK with the Office-compatible Carlito, Caladea and Liberation faces and the Noto symbol fonts. Apps signed with the same key use its fonts; without it they use Android's system fonts.

### Smaller Office apps

| APK | Upstream v0.7.5 | This fork | Smaller by |
| --- | --- | --- | --- |
| DeckCraft | 197.6 MB | 49.9 MB | 75% |
| GridCraft | 117.8 MB | 49.8 MB | 58% |
| WordCraft | 258.0 MB | 121.5 MB | 53% |

The fork's sizes are its GitHub Actions builds of 2026-12-20. The Office apps no longer embed the ArtCraft font collection; they use Android's system fonts or the font pack. Release builds use link-time optimisation, and WordCraft is also compiled for size (`opt-level="s"`), except its page layout, which keeps `opt-level=2`.

### Build changes

- Releases are built by GitHub Actions with fat LTO over one codegen unit; WordCraft uses thin LTO, since its fat-LTO link ran out of the runner's memory. Local builds keep thin LTO over 4 units, which peaks at 5.3 GB for WordCraft on an 8 GB machine.
- `ARTCRAFT_KEYSTORE_FILE`, `ARTCRAFT_KEYSTORE_PASSWORD_FILE` and `ARTCRAFT_KEY_ALIAS` sign with your own key instead of the repo's public `keys/artcraft-builder.jks`.
- Each local release build is versioned `<upstream>.<n>` (0.21.0.1, 0.21.0.2, …), so it installs over the previous one.
- File picker fixes: reopening a file no longer pushes the fresh copy back as an edit, and saves reach their destination without waiting for the next touch.

## Install

Download the APKs from [Releases](https://github.com/LeanFoundry/artcraft-android/releases). The fork's APKs are signed with the fork's key, not upstream's. Android refuses to update an app signed with a different key, so uninstall the upstream app first. Its local data goes with it.

## Build

Requirements and app flags are in the [upstream README](UPSTREAM-README.md#build-from-source).

```bash
bash build.sh -deckcraft        # one app; output/deckcraft-<version>.apk
bash build-sharepoint.sh        # output/artcraft-sharepoint-<version>.apk
bash build-fontpack.sh          # the font pack
```

Sign all three with the same key:

```bash
export ARTCRAFT_KEYSTORE_FILE=/path/to/key.p12 \
       ARTCRAFT_KEYSTORE_PASSWORD_FILE=/path/to/key.password \
       ARTCRAFT_KEY_ALIAS=mykey
```

## Staying in sync

`main` is upstream's `main` plus this fork's commits, rebased when upstream moves. Generic fixes are offered upstream as pull requests.

## License

MIT, as upstream. See [LICENSE](LICENSE).
