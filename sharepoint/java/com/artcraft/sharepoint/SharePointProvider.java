package com.artcraft.sharepoint;

import android.app.AuthenticationRequiredException;
import android.app.PendingIntent;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.pm.PackageManager;
import android.database.Cursor;
import android.database.MatrixCursor;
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

/**
 * SharePoint as a source in the system file picker (DocumentsUI), through Microsoft Graph.
 *
 * <p>Document IDs: {@code home} (the three site folders), {@code sites:followed},
 * {@code sites:recent} and {@code sites:all} (those folders), {@code site:<siteId>} (its document
 * libraries), {@code item:<driveId>:<itemId>} (a folder or file), and
 * {@code new:<driveId>:<parentItemId>:<name>} for a file the picker's Save dialog created that
 * does not exist on SharePoint until the app's first save commits it.</p>
 *
 * <p>Saving does not go through {@link #openDocument} write streams: the ArtCraft app's SAF
 * bridge (SafActivity) calls {@link #call} with method {@code commit}, so the upload runs
 * synchronously and a conflict or sign-in error reaches the app's save result instead of being
 * lost on stream close. The working copy stays in the app's own storage; the app manages it.</p>
 */
public class SharePointProvider extends DocumentsProvider {
    private static final String TAG = "SharePointProvider";
    static final String METHOD_COMMIT = "commit";
    /** {@code epoch}: how many sign-outs this app has seen; an app's copies from an older one are deleted. */
    static final String METHOD_EPOCH = "epoch";
    /** Downloads untouched for this long are deleted. */
    private static final long KEEP_COPIES_MS = 7L * 24 * 60 * 60 * 1000;
    private static final String HOME = "home";
    private static final java.util.Map<String, String> SITE_FOLDERS = java.util.Map.of(
            "sites:followed", "Favorites", "sites:recent", "Recent sites", "sites:all", "All sites");
    private static final String ITEM_SELECT =
            "?$select=id,name,size,lastModifiedDateTime,folder,file,eTag";

    private static final String[] ROOT_PROJECTION = {
            Root.COLUMN_ROOT_ID, Root.COLUMN_FLAGS, Root.COLUMN_TITLE, Root.COLUMN_SUMMARY,
            Root.COLUMN_DOCUMENT_ID, Root.COLUMN_ICON,
    };
    /**
     * Graph listings, fetched off the picker's thread. Rows stay fresh for a minute: the picker
     * re-reads a folder a few seconds after each fetch, and a shorter time refetched in a loop.
     */
    private final SharePointListings<java.util.List<Object[]>> listings = new SharePointListings<>(
            java.util.concurrent.Executors.newFixedThreadPool(3), 60_000, System::currentTimeMillis);
    private static final String[] DOCUMENT_PROJECTION = {
            Document.COLUMN_DOCUMENT_ID, Document.COLUMN_MIME_TYPE, Document.COLUMN_DISPLAY_NAME,
            Document.COLUMN_LAST_MODIFIED, Document.COLUMN_FLAGS, Document.COLUMN_SIZE,
    };

    @Override
    public boolean onCreate() {
        Context context = getContext();
        new Thread(() -> cleanCache(context, false), "sharepoint-clean").start();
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
                .add(Root.COLUMN_SUMMARY, setUp() ? prefs().getString("username", null) : "Not set up")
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
        String folder = SITE_FOLDERS.get(documentId);
        if (folder != null) {
            addDir(result, documentId, folder, 0);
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
        Uri uri = DocumentsContract.buildChildDocumentsUri(SharePointAuth.AUTHORITY, parentDocumentId);
        return listing("children:" + parentDocumentId, uri, projection, result -> {
            SharePointGraph graph = graph();
            if (HOME.equals(parentDocumentId)) {
                // As SharePoint's Sites page: favorites, recent and (search aside) every site.
                addDir(result, "sites:followed", "Favorites", 0);
                addDir(result, "sites:recent", "Recent sites", 0);
                addDir(result, "sites:all", "All sites", 0);
            } else if (parentDocumentId.equals("sites:followed")) {
                // Followed sites live on the user's OneDrive personal site; without one (no
                // license, or provisioning disabled) Graph answers 403.
                for (JSONObject site : graph.list("/me/followedSites?$select=id,displayName")) {
                    addDir(result, "site:" + site.optString("id"), site.optString("displayName"), 0);
                }
            } else if (parentDocumentId.equals("sites:recent")) {
                // Sites the user used lately, as Microsoft ranks them; the reference is "sites/<id>".
                for (JSONObject used : graph.list("/me/insights/used?$filter=ResourceVisualization/Type%20eq%20'spsite'")) {
                    String id = used.optJSONObject("resourceReference").optString("id");
                    addDir(result, "site:" + id.substring(id.indexOf('/') + 1),
                            used.optJSONObject("resourceVisualization").optString("title"), 0);
                }
            } else if (parentDocumentId.equals("sites:all")) {
                for (JSONObject site : graph.list("/sites?search=*&$select=id,displayName")) {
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
        });
    }

    /** Pull to refresh: the folder's next listing fetches again. */
    @Override
    public boolean refresh(Uri uri, Bundle extras, CancellationSignal signal) {
        String documentId = DocumentsContract.getDocumentId(uri);
        listings.invalidate("children:" + documentId);
        getContext().getContentResolver().notifyChange(
                DocumentsContract.buildChildDocumentsUri(SharePointAuth.AUTHORITY, documentId), null);
        return true;
    }

    /** Root search finds sites by name, including sites the user does not follow. */
    @Override
    public Cursor querySearchDocuments(String rootId, String query, String[] projection)
            throws FileNotFoundException {
        Uri uri = DocumentsContract.buildSearchDocumentsUri(SharePointAuth.AUTHORITY, rootId, query);
        return listing("search:" + query, uri, projection, result -> {
            for (JSONObject site : graph().list("/sites?search=" + URLEncoder.encode(query, "UTF-8")
                    + "&$select=id,displayName")) {
                addDir(result, "site:" + site.optString("id"), site.optString("displayName"), 0);
            }
        });
    }

    /** The user's recent files; empty when signed out, so the picker's Recents view stays usable. */
    @Override
    public Cursor queryRecentDocuments(String rootId, String[] projection) throws FileNotFoundException {
        try {
            if (SharePointAuth.account(getContext()) == null) {
                return new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
            }
        } catch (Exception e) {
            Log.w(TAG, "Recent SharePoint files unavailable", e);
            return new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
        }
        Uri uri = DocumentsContract.buildRecentDocumentsUri(SharePointAuth.AUTHORITY, rootId);
        return listing("recent", uri, projection, result -> {
            for (JSONObject entry : graph().list("/me/drive/recent")) {
                JSONObject item = entry.optJSONObject("remoteItem");
                if (item == null) item = entry;
                JSONObject parent = item.optJSONObject("parentReference");
                if (item.has("folder") || parent == null) continue;
                String drive = parent.optString("driveId");
                addItem(result, "item:" + drive + ":" + item.optString("id"), drive, item);
            }
        });
    }

    private interface Rows {
        void fill(MatrixCursor result) throws Exception;
    }

    /**
     * What {@link #listings} has for {@code key}, at once: the picker shows it with a spinner
     * while Graph answers, then queries again when {@code uri} changes.
     */
    private Cursor listing(String key, Uri uri, String[] projection, Rows rows) {
        android.content.ContentResolver resolver = getContext().getContentResolver();
        SharePointListings.Listing<java.util.List<Object[]>> got = listings.get(key, () -> {
            MatrixCursor fetched = new MatrixCursor(DOCUMENT_PROJECTION);
            rows.fill(fetched);
            java.util.List<Object[]> copy = new java.util.ArrayList<>();
            while (fetched.moveToNext()) {
                Object[] row = new Object[DOCUMENT_PROJECTION.length];
                for (int i = 0; i < row.length; i++) {
                    int type = fetched.getType(i);
                    row[i] = type == Cursor.FIELD_TYPE_NULL ? null
                            : type == Cursor.FIELD_TYPE_INTEGER ? (Object) fetched.getLong(i) : fetched.getString(i);
                }
                copy.add(row);
            }
            return copy;
        }, () -> resolver.notifyChange(uri, null));
        if (got.error instanceof AuthenticationRequiredException) throw (AuthenticationRequiredException) got.error;
        MatrixCursor result = new MatrixCursor(projection != null ? projection : DOCUMENT_PROJECTION);
        if (got.rows != null) {
            for (Object[] row : got.rows) {
                MatrixCursor.RowBuilder builder = result.newRow();
                for (int i = 0; i < row.length; i++) builder.add(DOCUMENT_PROJECTION[i], row[i]);
            }
        }
        Bundle extras = new Bundle();
        extras.putBoolean(DocumentsContract.EXTRA_LOADING, got.loading);
        if (got.error != null) {
            Log.w(TAG, "SharePoint listing " + key + " failed", got.error);
            extras.putString(DocumentsContract.EXTRA_ERROR, got.error.getMessage());
        }
        result.setExtras(extras);
        result.setNotificationUri(resolver, uri);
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
     * {@code commit}: upload the file in extra {@code file} (a read-only descriptor of the app's
     * working copy) to the document whose URI is in extra {@code uri}. Returns {@code result}:
     * {@code OK}, {@code REFUSED: <message>} or {@code ERROR: <message>}, the SAF bridge's commit
     * contract, and {@code action}, a screen for the app to open (sign-in or the overwrite offer):
     * this app runs in the background, where Android doesn't let it open one itself.
     * {@code epoch}: returns {@code epoch} (see {@link SharePointAuth#forget}).
     */
    @Override
    public Bundle call(String method, String arg, Bundle extras) {
        if (!METHOD_COMMIT.equals(method) && !METHOD_EPOCH.equals(method)) return super.call(method, arg, extras);
        // ContentProvider.call skips the provider's permission; only apps signed with this app's
        // key may upload through the signed-in account.
        if (!sameSigner(getContext().getPackageManager(), Binder.getCallingUid(), Process.myUid())) {
            throw new SecurityException(method + " is only for apps signed with the SharePoint app's key");
        }
        Bundle reply = new Bundle();
        if (METHOD_EPOCH.equals(method)) {
            reply.putLong("epoch", prefs().getLong("epoch", 0));
            return reply;
        }
        File src;
        try {
            src = File.createTempFile("upload-", null, cacheDir());
        } catch (java.io.IOException e) {
            reply.putString("result", "ERROR: SharePoint could not stage the file to save: " + e.getMessage());
            return reply;
        }
        try (ParcelFileDescriptor file = extras.getParcelable("file");
             java.io.InputStream in = new ParcelFileDescriptor.AutoCloseInputStream(file);
             java.io.OutputStream out = new java.io.FileOutputStream(src)) {
            SharePointGraph.copy(in, out);
        } catch (Exception e) {
            src.delete();
            reply.putString("result", "ERROR: SharePoint could not read the file to save: " + e.getMessage());
            return reply;
        }
        try {
            String documentId = DocumentsContract.getDocumentId(Uri.parse(extras.getString("uri")));
            reply.putString("result", commit(documentId, src, reply));
            reply.putLong("epoch", prefs().getLong("epoch", 0));
        } finally {
            src.delete();
        }
        return reply;
    }

    /** Whether the calling app is signed with this app's certificate. */
    static boolean sameSigner(PackageManager pm, int callingUid, int ownUid) {
        return pm.checkSignatures(callingUid, ownUid) == PackageManager.SIGNATURE_MATCH;
    }

    private String commit(String documentId, File src, Bundle reply) {
        String[] parts = documentId.split(":", 4);
        String itemKey = documentId;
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
                        SharePointAuth.AUTHORITY, "item:" + parts[1] + ":" + parts[2]);
                getContext().getContentResolver().notifyChange(parent, null);
            } else {
                itemKey = created != null ? created : documentId;
                String[] key = itemKey.split(":", 3);
                String etag = prefs().getString("etag:" + itemKey, null);
                item = graph.upload("/drives/" + key[1] + "/items/" + key[2], src, etag, false);
            }
            prefs().edit().putString("etag:" + itemKey, item.optString("eTag")).remove("offered:" + itemKey).apply();
            Log.i(TAG, "Uploaded " + src.length() + " bytes to " + itemKey);
            return "OK";
        } catch (AuthenticationRequiredException e) {
            reply.putParcelable("action", e.getUserAction());
            return "ERROR: Sign in to SharePoint, then save again";
        } catch (SharePointGraph.GraphException e) {
            Log.e(TAG, "SharePoint upload failed", e);
            if (e.status == 412) {
                PendingIntent offer = offerOverwrite(itemKey, src);
                if (offer != null) reply.putParcelable("action", offer);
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

    /** Keep the refused save; the screen that lets the user replace the SharePoint version with it, or null. */
    private PendingIntent offerOverwrite(String itemKey, File src) {
        // Once per opened copy: an app's AutoSave would otherwise reopen the offer on every save.
        // Later refusals still say so: an app that saves through the file watcher can't show it.
        if (prefs().getBoolean("offered:" + itemKey, false)) {
            Context context = getContext();
            new android.os.Handler(android.os.Looper.getMainLooper()).post(() -> android.widget.Toast.makeText(context,
                    "Not saved: the file changed on SharePoint. Reopen it, or Save As to keep yours.",
                    android.widget.Toast.LENGTH_LONG).show());
            return null;
        }
        prefs().edit().putBoolean("offered:" + itemKey, true).apply();
        File pending = new File(cacheDir(), "conflict-" + itemKey.hashCode());
        try (java.io.InputStream in = new java.io.FileInputStream(src);
             java.io.OutputStream out = new java.io.FileOutputStream(pending)) {
            SharePointGraph.copy(in, out);
        } catch (java.io.IOException e) {
            Log.e(TAG, "Could not keep the refused save", e);
            return null;
        }
        Intent intent = new Intent(getContext(), SharePointConflictActivity.class)
                .addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
                .putExtra(SharePointConflictActivity.EXTRA_ITEM, itemKey)
                .putExtra(SharePointConflictActivity.EXTRA_FILE, pending.getPath());
        return PendingIntent.getActivity(getContext(), itemKey.hashCode(), intent,
                PendingIntent.FLAG_IMMUTABLE | PendingIntent.FLAG_UPDATE_CURRENT);
    }

    /** Delete this app's downloads: every one when {@code all} (sign-out), otherwise those untouched for {@link #KEEP_COPIES_MS}. */
    static void cleanCache(Context context, boolean all) {
        long old = System.currentTimeMillis() - KEEP_COPIES_MS;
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

    private static boolean setUp() {
        try {
            SharePointConfig.read(SharePointConfig.FILE);
            return true;
        } catch (SharePointConfig.NotSetUp e) {
            return false;
        }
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
