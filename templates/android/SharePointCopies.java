package com.artcraft.saf;

import java.io.File;

/**
 * The app's working copies of files opened from the SharePoint app's provider. They live in this
 * app's storage, so this app deletes them: a copy that still matches SharePoint once it has gone
 * untouched for {@link #KEEP_MS}, and every copy from before a SharePoint sign-out (the provider's
 * epoch advanced), so the old account's files don't stay on the device. Plain Java, so the JVM
 * tests can run it.
 */
public final class SharePointCopies {
    /** The SharePoint app's DocumentsProvider (sharepoint/ in the builder). */
    public static final String AUTHORITY = "com.artcraft.sharepoint.documents";
    /** Preference key prefix; the rest of the key is the copy's absolute path. */
    public static final String PREFIX = "sharepoint:";
    static final long KEEP_MS = 7L * 24 * 60 * 60 * 1000;

    private SharePointCopies() { }

    /** The value to record for a copy that matched SharePoint when last modified at {@code stamp}; {@code epoch} -1 when unknown. */
    public static String record(long stamp, long epoch) {
        return stamp + ":" + epoch;
    }

    /**
     * Whether to delete {@code copy} and forget its record: it is gone, it predates a sign-out
     * ({@code epoch} is the provider's now, -1 when the SharePoint app doesn't answer), or it
     * matched SharePoint at its last save and has been untouched for {@link #KEEP_MS}. A copy with
     * edits SharePoint doesn't have is kept, so an unsaved or refused save is never lost.
     */
    public static boolean expired(File copy, String recorded, long epoch, long now) {
        if (!copy.exists()) return true;
        String[] parts = recorded.split(":", 2);
        long stamp, was;
        try {
            stamp = Long.parseLong(parts[0]);
            was = parts.length > 1 ? Long.parseLong(parts[1]) : -1;
        } catch (NumberFormatException e) {
            return false;
        }
        if (epoch >= 0 && was >= 0 && was != epoch) return true;
        long modified = copy.lastModified();
        return stamp == modified && modified < now - KEEP_MS;
    }
}
