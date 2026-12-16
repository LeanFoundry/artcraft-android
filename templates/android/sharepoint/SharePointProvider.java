package com.artcraft.sharepoint;

import android.app.AuthenticationRequiredException;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.pm.ShortcutInfo;
import android.content.pm.ShortcutManager;
import android.database.Cursor;
import android.database.MatrixCursor;
import android.graphics.drawable.Icon;
import android.net.Uri;
import android.os.Binder;
import android.os.Bundle;
import android.os.CancellationSignal;
import android.os.ParcelFileDescriptor;
import android.os.Process;
import android.provider.DocumentsContract;
import android.provider.DocumentsContract.Document;
import android.provider.DocumentsContract.Root;
import android.provider.DocumentsProvider;
import android.util.Log;
import android.webkit.MimeTypeMap;

import org.json.JSONObject;

import java.io.File;
import java.io.FileNotFoundException;
import java.net.URLEncoder;
import java.time.Instant;
import java.util.List;

/**
 * SharePoint as a source in the system file picker (DocumentsUI), through Microsoft Graph.
 *
 * <p>Document IDs: {@code home} (followed sites), {@code site:<siteId>} (its document
 * libraries), {@code item:<driveId>:<itemId>} (a folder or file), and
 * {@code new:<driveId>:<parentItemId>:<name>} for a file the picker's Save dialog created that
 * does not exist on SharePoint until the app's first save commits it.</p>
 *
 * <p>Saving does not go through {@link #openDocument} write streams: the app's SAF bridge calls
 * {@link #call} with method {@code commit}, so the upload runs synchronously and a conflict or
 * sign-in error reaches the app's save result instead of being lost on stream close.</p>
 */
public class SharePointProvider extends DocumentsProvider {
    private static final String TAG = "SharePointProvider";
    static final String METHOD_COMMIT = "commit";
    /** {@code staged}: the app copied a SharePoint file to the path in {@code arg}. */
    static final String METHOD_STAGED = "staged";
    /** Working copies untouched since their last download or upload are deleted after this. */
    private static final long KEEP_COPIES_MS = 7L * 24 * 60 * 60 * 1000;
    private static final String HOME = "home";
    private static final String ITEM_SELECT =
            "?$select=id,name,size,lastModifiedDateTime,folder,file,eTag";

    private static final String[] ROOT_PROJECTION = {
            Root.COLUMN_ROOT_ID, Root.COLUMN_FLAGS, Root.COLUMN_TITLE, Root.COLUMN_SUMMARY,
            Root.COLUMN_DOCUMENT_ID, Root.COLUMN_ICON,
    };
    private static final String[] DOCUMENT_PROJECTION = {
            Document.COLUMN_DOCUMENT_ID, Document.COLUMN_MIME_TYPE, Document.COLUMN_DISPLAY_NAME,
            Document.COLUMN_LAST_MODIFIED, Document.COLUMN_FLAGS, Document.COLUMN_SIZE,
    };

    @Override
    public boolean onCreate() {
        // Launcher long-press shortcut to the account screen ("Open copied link"); the provider starts with the app.
        Context context = getContext();
        ShortcutInfo account = new ShortcutInfo.Builder(context, "sharepoint")
                .setShortLabel("SharePoint")
                .setIcon(Icon.createWithResource(context, context.getApplicationInfo().icon))
                .setIntent(new Intent(Intent.ACTION_VIEW).setClass(context, SharePointSignInActivity.class))
                .build();
        context.getSystemService(ShortcutManager.class).setDynamicShortcuts(List.of(account));
        new Thread(() -> cleanCopies(context, false), "sharepoint-clean").start();
        return true;
    }

    @Override
    public Cursor queryRoots(String[] projection) {
        MatrixCursor result = new MatrixCursor(projection != null ? projection : ROOT_PROJECTION);
        Context c = getContext();
        result.newRow()
                .add(Root.COLUMN_ROOT_ID, "sharepoint")
                .add(Root.COLUMN_FLAGS, Root.FLAG_SUPPORTS_CREATE | Root.FLAG_SUPPORTS_SEARCH
                        | Root.FLAG_SUPPORTS_RECENTS)
                .add(Root.COLUMN_TITLE, "SharePoint")
                .add(Root.COLUMN_SUMMARY, prefs().getString("username", null))
                .add(Root.COLUMN_DOCUMENT_ID, HOME)
                .add(Root.COLUMN_ICON, c.getApplicationInfo().icon);
        return result;
    }

    @Override
    public Cursor queryDocument(String documentId, String[] projection) throws FileNotFoundException {
        MatrixCursor result = new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
        if (HOME.equals(documentId)) {
            addDir(result, HOME, "SharePoint", 0);
            return result;
        }
        String[] parts = documentId.split(":", 4);
        if (parts[0].equals("new")) {
            String created = prefs().getString("created:" + documentId, null);
            if (created == null) {
                result.newRow()
                        .add(Document.COLUMN_DOCUMENT_ID, documentId)
                        .add(Document.COLUMN_MIME_TYPE, mimeFor(parts[3]))
                        .add(Document.COLUMN_DISPLAY_NAME, parts[3])
                        .add(Document.COLUMN_SIZE, 0)
                        .add(Document.COLUMN_FLAGS, Document.FLAG_SUPPORTS_WRITE | Document.FLAG_SUPPORTS_RENAME);
                return result;
            }
            parts = created.split(":", 3);
        }
        SharePointGraph graph = graph();
        try {
            if (parts[0].equals("site")) {
                JSONObject site = graph.get("/sites/" + parts[1] + "?$select=id,displayName");
                addDir(result, documentId, site.optString("displayName"), 0);
            } else if (parts[0].equals("item")) {
                JSONObject item = graph.get("/drives/" + parts[1] + "/items/" + parts[2] + ITEM_SELECT);
                addItem(result, documentId, parts[1], item);
            } else {
                throw new FileNotFoundException("Unknown document " + documentId);
            }
        } catch (FileNotFoundException e) {
            throw e;
        } catch (Exception e) {
            throw notFound(e);
        }
        return result;
    }

    @Override
    public Cursor queryChildDocuments(String parentDocumentId, String[] projection, String sortOrder)
            throws FileNotFoundException {
        MatrixCursor result = new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
        SharePointGraph graph = graph();
        try {
            if (HOME.equals(parentDocumentId)) {
                // Followed sites live on the user's OneDrive personal site; without one (no
                // license, or provisioning disabled) Graph answers 403. List every site the
                // user can reach instead, as when they follow none.
                java.util.List<JSONObject> sites;
                try {
                    sites = graph.list("/me/followedSites?$select=id,displayName");
                } catch (SharePointGraph.GraphException e) {
                    Log.i(TAG, "Followed sites unavailable, listing all sites", e);
                    sites = java.util.Collections.emptyList();
                }
                if (sites.isEmpty()) sites = graph.list("/sites?search=*&$select=id,displayName");
                for (JSONObject site : sites) {
                    addDir(result, "site:" + site.optString("id"), site.optString("displayName"), 0);
                }
            } else if (parentDocumentId.startsWith("site:")) {
                String site = parentDocumentId.substring(5);
                for (JSONObject drive : graph.list("/sites/" + site + "/drives?$select=id,name")) {
                    addDir(result, "item:" + drive.optString("id") + ":root", drive.optString("name"), 0);
                }
            } else if (parentDocumentId.startsWith("item:")) {
                String[] parts = parentDocumentId.split(":", 3);
                for (JSONObject item : graph.list("/drives/" + parts[1] + "/items/" + parts[2]
                        + "/children" + ITEM_SELECT + "&$top=200")) {
                    addItem(result, "item:" + parts[1] + ":" + item.optString("id"), parts[1], item);
                }
            }
        } catch (Exception e) {
            throw notFound(e);
        }
        return result;
    }

    /** Root search finds sites by name, including sites the user does not follow. */
    @Override
    public Cursor querySearchDocuments(String rootId, String query, String[] projection)
            throws FileNotFoundException {
        MatrixCursor result = new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
        try {
            for (JSONObject site : graph().list("/sites?search=" + URLEncoder.encode(query, "UTF-8")
                    + "&$select=id,displayName")) {
                addDir(result, "site:" + site.optString("id"), site.optString("displayName"), 0);
            }
        } catch (Exception e) {
            throw notFound(e);
        }
        return result;
    }

    /** The user's recent files; empty when signed out, so the picker's Recents view stays usable. */
    @Override
    public Cursor queryRecentDocuments(String rootId, String[] projection) {
        MatrixCursor result = new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
        try {
            if (SharePointAuth.account(getContext()) == null) return result;
            for (JSONObject entry : graph().list("/me/drive/recent")) {
                JSONObject item = entry.optJSONObject("remoteItem");
                if (item == null) item = entry;
                JSONObject parent = item.optJSONObject("parentReference");
                if (item.has("folder") || parent == null) continue;
                String drive = parent.optString("driveId");
                addItem(result, "item:" + drive + ":" + item.optString("id"), drive, item);
            }
        } catch (Exception e) {
            Log.w(TAG, "Recent SharePoint files unavailable", e);
        }
        return result;
    }

    @Override
    public String createDocument(String parentDocumentId, String mimeType, String displayName)
            throws FileNotFoundException {
        if (!parentDocumentId.startsWith("item:")) {
            throw new FileNotFoundException("Choose a folder inside a document library");
        }
        String[] parts = parentDocumentId.split(":", 3);
        String stem = displayName, extension = "";
        int dot = displayName.lastIndexOf('.');
        if (dot > 0) { stem = displayName.substring(0, dot); extension = displayName.substring(dot); }
        SharePointGraph graph = graph();
        for (int attempt = 1; attempt <= 100; attempt++) {
            String name = attempt == 1 ? displayName : stem + " (" + attempt + ")" + extension;
            try {
                graph.get("/drives/" + parts[1] + "/items/" + parts[2] + ":/" + encodePath(name) + ":?$select=id");
            } catch (SharePointGraph.GraphException e) {
                if (e.status == 404) return "new:" + parts[1] + ":" + parts[2] + ":" + name;
                throw notFound(e);
            } catch (Exception e) {
                throw notFound(e);
            }
        }
        throw new FileNotFoundException("No free name for " + displayName);
    }

    /** Only a not-yet-uploaded document can be renamed (the app fixes its extension after Save). */
    @Override
    public String renameDocument(String documentId, String displayName) throws FileNotFoundException {
        String[] parts = documentId.split(":", 4);
        if (!parts[0].equals("new") || prefs().contains("created:" + documentId)) {
            throw new UnsupportedOperationException("Rename is not supported for SharePoint files");
        }
        return "new:" + parts[1] + ":" + parts[2] + ":" + displayName;
    }

    @Override
    public ParcelFileDescriptor openDocument(String documentId, String mode, CancellationSignal signal)
            throws FileNotFoundException {
        String[] parts = documentId.split(":", 4);
        if (parts[0].equals("new") && !prefs().contains("created:" + documentId)) {
            // Nothing on SharePoint yet: an empty scratch file stands in until the first commit.
            File scratch = new File(cacheDir(), "new-" + Integer.toHexString(documentId.hashCode()));
            return ParcelFileDescriptor.open(scratch, ParcelFileDescriptor.parseMode(mode));
        }
        if (!"r".equals(mode)) {
            throw new FileNotFoundException("SharePoint files are saved through the app's commit, not write streams");
        }
        String itemKey = resolve(documentId);
        String[] item = itemKey.split(":", 3);
        try {
            File dest = new File(cacheDir(), item[1].hashCode() + "-" + item[2]);
            // The link screen downloads first, then the app opens the same item: reuse that copy.
            if (System.currentTimeMillis() - dest.lastModified() < 60_000) {
                return ParcelFileDescriptor.open(dest, ParcelFileDescriptor.MODE_READ_ONLY);
            }
            SharePointGraph graph = graph();
            String itemPath = "/drives/" + item[1] + "/items/" + item[2];
            JSONObject meta = graph.get(itemPath + "?$select=id,eTag");
            try {
                graph.download(itemPath, dest);
            } catch (Exception e) {
                dest.delete(); // a partial copy must never be reused
                throw e;
            }
            // A fresh copy: a conflict on it may offer the overwrite again.
            prefs().edit().putString("etag:" + itemKey, meta.optString("eTag")).remove("offered:" + itemKey).apply();
            return ParcelFileDescriptor.open(dest, ParcelFileDescriptor.MODE_READ_ONLY);
        } catch (Exception e) {
            throw notFound(e);
        }
    }

    /**
     * {@code commit}: upload the file at {@code arg} to the document whose URI is in extra
     * {@code uri}. Returns {@code result}: {@code OK} or {@code ERROR: <message>}, the SAF
     * bridge's commit contract.
     */
    @Override
    public Bundle call(String method, String arg, Bundle extras) {
        if (!METHOD_COMMIT.equals(method) && !METHOD_STAGED.equals(method)) return super.call(method, arg, extras);
        // ContentProvider.call skips the provider's permission; only this app may upload its files.
        if (Binder.getCallingUid() != Process.myUid()) throw new SecurityException(method + " is internal");
        if (METHOD_STAGED.equals(method)) {
            recordCopy(getContext(), new File(arg), new File(arg).lastModified());
            return null;
        }
        Bundle reply = new Bundle();
        reply.putString("result", commit(DocumentsContract.getDocumentId(Uri.parse(extras.getString("uri"))), new File(arg)));
        return reply;
    }

    private String commit(String documentId, File src) {
        String[] parts = documentId.split(":", 4);
        String itemKey = documentId;
        long stamp = src.lastModified(); // before the upload, so a write during it stays unsynced
        try {
            SharePointGraph graph = new SharePointGraph(SharePointAuth.token(getContext()));
            String created = prefs().getString("created:" + documentId, null);
            JSONObject item;
            if (parts[0].equals("new") && created == null) {
                String path = "/drives/" + parts[1] + "/items/" + parts[2] + ":/" + encodePath(parts[3]) + ":";
                item = graph.upload(path, src, null, true);
                itemKey = "item:" + parts[1] + ":" + item.optString("id");
                prefs().edit().putString("created:" + documentId, itemKey).apply();
                Uri parent = DocumentsContract.buildDocumentUri(
                        SharePointAuth.authority(getContext()), "item:" + parts[1] + ":" + parts[2]);
                getContext().getContentResolver().notifyChange(parent, null);
            } else {
                itemKey = created != null ? created : documentId;
                String[] key = itemKey.split(":", 3);
                String etag = prefs().getString("etag:" + itemKey, null);
                item = graph.upload("/drives/" + key[1] + "/items/" + key[2], src, etag, false);
            }
            prefs().edit().putString("etag:" + itemKey, item.optString("eTag")).remove("offered:" + itemKey).apply();
            recordCopy(getContext(), src, stamp);
            Log.i(TAG, "Uploaded " + src.length() + " bytes to " + itemKey);
            return "OK";
        } catch (AuthenticationRequiredException e) {
            getContext().startActivity(new Intent(getContext(), SharePointSignInActivity.class)
                    .addFlags(Intent.FLAG_ACTIVITY_NEW_TASK));
            return "ERROR: Sign in to SharePoint, then save again";
        } catch (SharePointGraph.GraphException e) {
            Log.e(TAG, "SharePoint upload failed", e);
            if (e.status == 412) {
                offerOverwrite(itemKey, src);
                // REFUSED, not ERROR: retrying can't help, and each retry would reopen the offer.
                return "REFUSED: The file changed on SharePoint since you opened it. Overwrite it, or save under a new name to keep both";
            }
            if (e.status == 409) return "ERROR: A file with this name already exists on SharePoint";
            return "ERROR: SharePoint upload failed: " + e.getMessage();
        } catch (Exception e) {
            Log.e(TAG, "SharePoint upload failed", e);
            return "ERROR: SharePoint upload failed: " + e.getMessage();
        }
    }

    /** Keep the refused save and let the user replace the SharePoint version with it. */
    private void offerOverwrite(String itemKey, File src) {
        // Once per opened copy: an app's AutoSave would otherwise reopen the offer on every save.
        // Later refusals still say so: an app that saves through the file watcher can't show it.
        if (prefs().getBoolean("offered:" + itemKey, false)) {
            Context context = getContext();
            new android.os.Handler(android.os.Looper.getMainLooper()).post(() -> android.widget.Toast.makeText(context,
                    "Not saved: the file changed on SharePoint. Reopen it, or Save As to keep yours.",
                    android.widget.Toast.LENGTH_LONG).show());
            return;
        }
        prefs().edit().putBoolean("offered:" + itemKey, true).apply();
        File pending = new File(cacheDir(), "conflict-" + itemKey.hashCode());
        try (java.io.InputStream in = new java.io.FileInputStream(src);
             java.io.OutputStream out = new java.io.FileOutputStream(pending)) {
            SharePointGraph.copy(in, out);
        } catch (java.io.IOException e) {
            Log.e(TAG, "Could not keep the refused save", e);
            return;
        }
        getContext().startActivity(new Intent(getContext(), SharePointConflictActivity.class)
                .addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
                .putExtra(SharePointConflictActivity.EXTRA_ITEM, itemKey)
                .putExtra(SharePointConflictActivity.EXTRA_FILE, pending.getPath())
                .putExtra(SharePointConflictActivity.EXTRA_COPY, src.getPath())
                .putExtra(SharePointConflictActivity.EXTRA_COPY_STAMP, src.lastModified()));
    }

    /** Remember that working copy {@code copy} matched SharePoint when it was last modified at {@code stamp}. */
    static void recordCopy(Context context, File copy, long stamp) {
        context.getSharedPreferences(SharePointAuth.PREFS, Context.MODE_PRIVATE).edit()
                .putLong("copy:" + copy.getPath(), stamp).apply();
    }

    /**
     * Delete the app's copies of SharePoint files: every one when {@code all} (sign-out),
     * otherwise only working copies and downloads untouched for {@link #KEEP_COPIES_MS} whose
     * working copy still matches SharePoint, so an unsaved or refused save is never lost.
     */
    static void cleanCopies(Context context, boolean all) {
        SharedPreferences prefs = context.getSharedPreferences(SharePointAuth.PREFS, Context.MODE_PRIVATE);
        SharedPreferences.Editor edit = prefs.edit();
        long old = System.currentTimeMillis() - KEEP_COPIES_MS;
        for (java.util.Map.Entry<String, ?> entry : prefs.getAll().entrySet()) {
            if (!entry.getKey().startsWith("copy:")) continue;
            File copy = new File(entry.getKey().substring("copy:".length()));
            long modified = copy.lastModified();
            boolean synced = entry.getValue() instanceof Long && (Long) entry.getValue() == modified;
            if (!copy.exists() || all || (synced && modified < old)) {
                if (copy.delete()) Log.i(TAG, "Deleted the SharePoint copy " + copy);
                edit.remove(entry.getKey());
            }
        }
        edit.apply();
        File[] cached = new File(context.getCacheDir(), "sharepoint").listFiles();
        if (cached == null) return;
        for (File file : cached) {
            if (all || file.lastModified() < old) file.delete();
        }
    }

    /** {@code item:} key of a document, following a committed {@code new:} ID to its item. */
    private String resolve(String documentId) throws FileNotFoundException {
        if (documentId.startsWith("item:")) return documentId;
        String created = prefs().getString("created:" + documentId, null);
        if (created == null) throw new FileNotFoundException("Unknown document " + documentId);
        return created;
    }

    private SharePointGraph graph() throws FileNotFoundException {
        try {
            return new SharePointGraph(SharePointAuth.token(getContext()));
        } catch (Exception e) {
            throw notFound(e);
        }
    }

    private static void addDir(MatrixCursor result, String id, String name, int flags) {
        result.newRow()
                .add(Document.COLUMN_DOCUMENT_ID, id)
                .add(Document.COLUMN_MIME_TYPE, Document.MIME_TYPE_DIR)
                .add(Document.COLUMN_DISPLAY_NAME, name)
                .add(Document.COLUMN_FLAGS, flags);
    }

    private static void addItem(MatrixCursor result, String id, String drive, JSONObject item) {
        String name = item.optString("name");
        boolean folder = item.has("folder");
        long modified = 0;
        try {
            modified = Instant.parse(item.optString("lastModifiedDateTime")).toEpochMilli();
        } catch (Exception ignored) { }
        result.newRow()
                .add(Document.COLUMN_DOCUMENT_ID, id)
                .add(Document.COLUMN_MIME_TYPE, folder ? Document.MIME_TYPE_DIR : mimeFor(name))
                .add(Document.COLUMN_DISPLAY_NAME, name)
                .add(Document.COLUMN_SIZE, folder ? null : item.optLong("size"))
                .add(Document.COLUMN_LAST_MODIFIED, modified == 0 ? null : modified)
                .add(Document.COLUMN_FLAGS, folder ? Document.FLAG_DIR_SUPPORTS_CREATE : Document.FLAG_SUPPORTS_WRITE);
    }

    private static String mimeFor(String name) {
        int dot = name.lastIndexOf('.');
        String type = dot < 0 ? null
                : MimeTypeMap.getSingleton().getMimeTypeFromExtension(name.substring(dot + 1).toLowerCase());
        return type != null ? type : "application/octet-stream";
    }

    private static String encodePath(String name) throws java.io.UnsupportedEncodingException {
        return URLEncoder.encode(name, "UTF-8").replace("+", "%20");
    }

    private static FileNotFoundException notFound(Exception e) {
        if (e instanceof AuthenticationRequiredException) throw (AuthenticationRequiredException) e;
        FileNotFoundException wrapped = new FileNotFoundException(e.getMessage());
        wrapped.initCause(e);
        return wrapped;
    }

    private File cacheDir() {
        File dir = new File(getContext().getCacheDir(), "sharepoint");
        dir.mkdirs();
        return dir;
    }

    private SharedPreferences prefs() {
        return getContext().getSharedPreferences(SharePointAuth.PREFS, Context.MODE_PRIVATE);
    }
}
