#!/usr/bin/env python3
"""Tests for the ArtCraft SharePoint app (sharepoint/, lib/sharepoint_app.py) and the Office
apps' side of it (templates/android/SharePointCopies.java, SafActivity)."""

import re
import shutil
import subprocess  # nosec B404 - runs javac/java with argv lists
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "lib"))

import sharepoint_app  # noqa: E402

JAVA = ROOT / "sharepoint" / "java" / "com" / "artcraft" / "sharepoint"
ANDROID = "{http://schemas.android.com/apk/res/android}"

CONFIG_HARNESS = r"""
package com.artcraft.sharepoint;

import java.io.File;
import java.nio.file.Files;

public class Harness {
    static void show(String json, File file) {
        try {
            if (json != null) Files.write(file.toPath(), json.getBytes("UTF-8"));
            SharePointConfig c = SharePointConfig.read(file);
            System.out.println("ok " + c.key());
        } catch (SharePointConfig.NotSetUp e) {
            System.out.println("not set up: " + e.getMessage().split("\n")[0]);
        } catch (Exception e) {
            System.out.println("crash " + e);
        }
    }

    public static void main(String[] args) throws Exception {
        File dir = Files.createTempDirectory("sp").toFile();
        File file = new File(dir, "c.json");
        show(null, file);
        show("{\"client_id\": \"AAAAAAAA-1111-2222-3333-444444444444\", \"tenant_id\":\"bbbbbbbb-5555-6666-7777-888888888888\"}", file);
        show("{\"client_id\": \"aaaaaaaa-1111-2222-3333-444444444444\"}", file);
        show("{\"client_id\": \"not-a-guid\", \"tenant_id\": \"bbbbbbbb-5555-6666-7777-888888888888\"}", file);
        show("garbage", file);
        file.delete();
        dir.delete();
    }
}
"""

COPIES_HARNESS = r"""
import com.artcraft.saf.SharePointCopies;
import java.io.File;
import java.nio.file.Files;

public class Harness {
    public static void main(String[] args) throws Exception {
        File copy = Files.createTempFile("copy", ".pptx").toFile();
        long day = 24L * 60 * 60 * 1000, now = System.currentTimeMillis();
        copy.setLastModified(now - 8 * day);
        long old = copy.lastModified();
        StringBuilder out = new StringBuilder();
        // synced and 8 days old; synced but this epoch is newer (signed out); edited since the save;
        // synced but recent; synced, old, SharePoint app gone (-1); epoch unknown at record time.
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old, 3), 3, now)).append(' ');
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old, 3), 4, now + 0)).append(' ');
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old - 1, 3), 4 - 1, now)).append(' ');
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old, 3), 3, old + day)).append(' ');
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old - 1, 3), -1, now)).append(' ');
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old - 1, -1), 5, now)).append(' ');
        copy.delete();
        out.append(SharePointCopies.expired(copy, SharePointCopies.record(old, 3), 3, now));
        System.out.println(out);
    }
}
"""

LISTINGS_HARNESS = r"""
package com.artcraft.sharepoint;

import java.util.ArrayDeque;

public class Harness {
    static ArrayDeque<Runnable> queue = new ArrayDeque<>();
    static long now = 1000;
    static int changed = 0;
    static String next = "A";

    static String show(SharePointListings<String> l) {
        SharePointListings.Listing<String> got = l.get("k", () -> {
            if (next == null) throw new java.io.IOException("offline");
            return next;
        }, () -> changed++);
        return got.rows + "/" + got.loading + "/" + (got.error == null ? "-" : got.error.getMessage())
                + "/q" + queue.size() + "/c" + changed;
    }

    public static void main(String[] args) {
        SharePointListings<String> l = new SharePointListings<>(queue::add, 5000, () -> now);
        StringBuilder out = new StringBuilder();
        out.append(show(l)).append(' ');            // first open: answers at once, fetch queued
        out.append(show(l)).append(' ');            // asked again while loading: no second fetch
        queue.poll().run();
        out.append(show(l)).append(' ');            // fetched: rows, fresh, nothing queued
        now += 5000; next = "B";
        out.append(show(l)).append(' ');            // stale: old rows at once, refetch queued
        queue.poll().run();
        out.append(show(l)).append(' ');
        now += 5000; next = null;
        show(l); queue.poll().run();
        out.append(show(l)).append(' ');            // failed: the error once, rows kept, no retry yet
        next = "C";
        out.append(show(l)).append(' ');            // asked again (pull to refresh): retries
        queue.poll().run();
        out.append(show(l)).append(' ');            // fresh again
        l.invalidate("k");
        out.append(show(l));                        // pull to refresh within the fresh time: refetches
        System.out.println(out);
    }
}
"""


def run_java(test, sources, harness_package_dir, harness):
    """Compile `sources` plus the harness and run it; its stdout lines."""
    javac, java = shutil.which("javac"), shutil.which("java")
    if not javac or not java:
        test.skipTest("needs a JDK")
    with tempfile.TemporaryDirectory() as tmp:
        src, out = Path(tmp) / "src", Path(tmp) / "out"
        (src / harness_package_dir).mkdir(parents=True)
        (src / harness_package_dir / "Harness.java").write_text(harness)
        compiled = subprocess.run(  # nosec B603 - trusted local tool, argv list, no shell
            [javac, "-J-Xmx256m", "-d", str(out), *map(str, sources), str(src / harness_package_dir / "Harness.java")],
            capture_output=True, text=True, timeout=120, shell=False)
        test.assertEqual(compiled.returncode, 0, compiled.stderr)
        main = ".".join(Path(harness_package_dir).parts + ("Harness",))
        ran = subprocess.run([java, "-Xmx128m", "-cp", str(out), main],  # nosec B603 - trusted local tool, argv list
                             capture_output=True, text=True, timeout=120, shell=False)
        test.assertEqual(ran.returncode, 0, ran.stderr)
        return ran.stdout.splitlines()


class TestSharePointApp(unittest.TestCase):
    def test_config_file_needs_both_ids_as_guids(self):
        lines = run_java(self, [JAVA / "SharePointConfig.java"], "com/artcraft/sharepoint", CONFIG_HARNESS)
        self.assertEqual(len(lines), 5, lines)
        self.assertTrue(lines[0].startswith("not set up: SharePoint is not set up. Create "), lines[0])
        self.assertEqual(lines[1], "ok aaaaaaaa-1111-2222-3333-444444444444/bbbbbbbb-5555-6666-7777-888888888888")
        self.assertRegex(lines[2], r'^not set up: .* has no "tenant_id"')
        self.assertRegex(lines[3], r'^not set up: .*: client_id "not-a-guid" is not a GUID\.$')
        self.assertRegex(lines[4], r'^not set up: .* has no "client_id"')

    def test_picker_gets_listings_at_once_and_a_reload_when_graph_answers(self):
        lines = run_java(self, [JAVA / "SharePointListings.java"], "com/artcraft/sharepoint", LISTINGS_HARNESS)
        self.assertEqual(lines, [" ".join([
            "null/true/-/q1/c0", "null/true/-/q1/c0", "A/false/-/q0/c1", "A/true/-/q1/c1",
            "B/false/-/q0/c2", "B/false/offline/q0/c3", "B/true/-/q1/c3", "C/false/-/q0/c4", "C/true/-/q1/c4"])])

    def test_root_lists_favorite_recent_and_all_sites_like_sharepoints_sites_page(self):
        provider = (JAVA / "SharePointProvider.java").read_text()
        home = provider[provider.index("if (HOME.equals(parentDocumentId)) {"):provider.index('} else if (parentDocumentId.startsWith("site:")) {')]
        for folder in ('"sites:followed", "Favorites"', '"sites:recent", "Recent sites"', '"sites:all", "All sites"'):
            self.assertIn(folder, home)
        self.assertIn('"/me/followedSites?$select=id,displayName"', provider)
        self.assertIn("/me/insights/used?$filter=ResourceVisualization/Type%20eq%20'spsite'", provider)
        self.assertIn('"/sites?search=*&$select=id,displayName"', provider)
        self.assertNotIn("SPDIAG", provider)

    def test_office_app_deletes_old_and_signed_out_copies_only(self):
        lines = run_java(self, [ROOT / "templates" / "android" / "SharePointCopies.java"], "", COPIES_HARNESS)
        self.assertEqual(lines, ["true true false false false false true"])

    def test_only_same_signer_apps_reach_commit_and_epoch(self):
        provider = (JAVA / "SharePointProvider.java").read_text()
        call = provider[provider.index("public Bundle call("):provider.index("static boolean sameSigner(")]
        check = call.index("if (!sameSigner(getContext().getPackageManager(), Binder.getCallingUid(), Process.myUid()))")
        self.assertLess(check, call.index("METHOD_EPOCH.equals(method)) {"))
        self.assertLess(check, call.index('extras.getParcelable("file")'))
        self.assertIn("pm.checkSignatures(callingUid, ownUid) == PackageManager.SIGNATURE_MATCH", provider)
        # The provider never opens a screen itself (Android blocks that from the background).
        self.assertNotIn("startActivity(", provider)

    def test_one_authority_across_the_apps(self):
        authority = "com.artcraft.sharepoint.documents"
        manifest = ET.parse(ROOT / "sharepoint" / "AndroidManifest.xml").getroot()
        provider = manifest.find("application/provider")
        self.assertEqual(provider.get(ANDROID + "authorities"), authority)
        self.assertEqual(provider.get(ANDROID + "permission"), "android.permission.MANAGE_DOCUMENTS")
        self.assertIn(f'AUTHORITY = "{authority}"', (JAVA / "SharePointAuth.java").read_text())
        self.assertIn(f'AUTHORITY = "{authority}"', (ROOT / "templates" / "android" / "SharePointCopies.java").read_text())
        saf = (ROOT / "templates" / "android" / "SafActivity.java").read_text()
        self.assertEqual(saf.count("SharePointCopies.AUTHORITY.equals(uri.getAuthority())"), 2)
        self.assertNotIn('".sharepoint"', saf)
        redirect = [a for a in manifest.iter("activity") if a.get(ANDROID + "name").endswith("BrowserTabActivity")][0]
        self.assertEqual(redirect.find("intent-filter/data").get(ANDROID + "host"), "com.artcraft.sharepoint")

    def test_no_build_time_tenant_ids(self):
        for java in JAVA.glob("*.java"):
            self.assertIsNone(re.search(r"__[A-Z_]+__", java.read_text()), java.name)

    def test_gradle_project_is_java_only_with_msal(self):
        with tempfile.TemporaryDirectory() as tmp:
            build = Path(tmp) / "sharepoint"
            sys.argv = ["sharepoint_app.py", str(ROOT), str(build)]
            sharepoint_app.main(sys.argv)
            gradle = (build / "android" / "build.gradle").read_text()
            self.assertIn("applicationId 'com.artcraft.sharepoint'", gradle)
            self.assertIn("implementation 'com.microsoft.identity.client:msal:8.7.1'", gradle)
            self.assertNotIn("games-activity", gradle)
            self.assertNotIn("jniLibs.srcDirs", gradle)
            self.assertIn("Duo-SDK-Feed", (build / "android" / "settings.gradle").read_text())
            self.assertTrue((build / "java" / "com" / "artcraft" / "sharepoint" / "SharePointProvider.java").is_file())
            self.assertTrue((build / "android" / "gradlew").stat().st_mode & 0o100)


if __name__ == "__main__":
    unittest.main()
