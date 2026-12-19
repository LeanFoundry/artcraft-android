package com.artcraft.fonts;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;

/**
 * The optional ArtCraft font pack ({@code com.artcraft.fonts}): an assets-only APK with
 * Office-compatible Latin faces and symbol fonts. The app copies the pack's {@code assets/fonts}
 * into {@code files/font-pack}, which {@code system_fonts.rs} links in with the device's fonts.
 *
 * <p>No Android types here, so the copy logic is tested on a plain JVM; the activity supplies
 * the package lookup and the pack's assets.</p>
 */
public final class FontPack {
    public static final String PACKAGE = "com.artcraft.fonts";
    public static final String DIR = "font-pack";
    private static final String STAMP = ".stamp";

    /** The pack's fonts, read from its assets. */
    public interface Source {
        String[] list() throws IOException;

        InputStream open(String name) throws IOException;
    }

    private FontPack() {}

    /**
     * What the copy should match: the pack's version and install time, or {@code null} when there
     * is no usable pack (not installed, or signed with another key, so another app can't inject
     * fonts).
     */
    public static String stamp(boolean installed, boolean sameSigner, long versionCode, long lastUpdateTime) {
        return installed && sameSigner ? versionCode + ":" + lastUpdateTime : null;
    }

    /**
     * Brings {@code dir} in line with {@code wanted}: nothing when the copy already matches, an
     * empty folder when there is no pack, otherwise a fresh copy of every font. Returns whether
     * it changed anything.
     */
    public static boolean sync(File dir, String wanted, Source source) throws IOException {
        File stamp = new File(dir, STAMP);
        String have = stamp.isFile() ? new String(Files.readAllBytes(stamp.toPath()), StandardCharsets.UTF_8) : null;
        if (wanted == null ? have == null : wanted.equals(have)) {
            return false;
        }
        File[] old = dir.listFiles();
        if (old != null) {
            for (File f : old) {
                if (!f.delete()) {
                    throw new IOException("cannot delete " + f);
                }
            }
        }
        if (wanted == null) {
            return true;
        }
        if (!dir.isDirectory() && !dir.mkdirs()) {
            throw new IOException("cannot create " + dir);
        }
        for (String name : source.list()) {
            try (InputStream in = source.open(name);
                 OutputStream out = new FileOutputStream(new File(dir, name))) {
                byte[] buf = new byte[64 * 1024];
                int read;
                while ((read = in.read(buf)) != -1) {
                    out.write(buf, 0, read);
                }
            }
        }
        // Written last: an interrupted copy has no stamp and is redone on the next start.
        Files.write(stamp.toPath(), wanted.getBytes(StandardCharsets.UTF_8));
        return true;
    }
}
