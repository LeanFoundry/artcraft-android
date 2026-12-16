package com.artcraft.sharepoint;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.RandomAccessFile;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;

/** Minimal blocking Microsoft Graph client: JSON GETs, downloads and uploads. */
final class SharePointGraph {
    static final String BASE = "https://graph.microsoft.com/v1.0";
    /** Graph's limit for a single-request upload; larger files go through an upload session. */
    private static final long SIMPLE_UPLOAD_MAX = 4L * 1024 * 1024;
    /** Upload-session chunks must be a multiple of 320 KiB. */
    private static final int CHUNK = 10 * 320 * 1024;

    static final class GraphException extends IOException {
        final int status;
        GraphException(int status, String message) {
            super("Graph HTTP " + status + ": " + message);
            this.status = status;
        }
    }

    private final String token;

    SharePointGraph(String token) {
        this.token = token;
    }

    JSONObject get(String pathOrUrl) throws IOException {
        HttpURLConnection c = open(pathOrUrl, "GET", true);
        return json(c);
    }

    /** All entries of a collection, following {@code @odata.nextLink}. */
    List<JSONObject> list(String path) throws IOException {
        List<JSONObject> items = new ArrayList<>();
        String next = path;
        while (next != null) {
            JSONObject page = get(next);
            JSONArray value = page.optJSONArray("value");
            if (value != null) {
                for (int i = 0; i < value.length(); i++) items.add(value.optJSONObject(i));
            }
            next = page.optString("@odata.nextLink", null);
        }
        return items;
    }

    /**
     * Download an item's content ({@code itemPath}, e.g. {@code /drives/D/items/I}) to a file.
     * Graph redirects to a pre-authenticated URL, which must not receive the token; SharePoint
     * does not always offer that URL as {@code @microsoft.graph.downloadUrl} metadata.
     */
    void download(String itemPath, File dest) throws IOException {
        HttpURLConnection c = open(itemPath + "/content", "GET", true);
        c.setInstanceFollowRedirects(false);
        int status = c.getResponseCode();
        if (status >= 300 && status < 400) {
            String location = c.getHeaderField("Location");
            c.disconnect();
            c = (HttpURLConnection) new URL(location).openConnection();
            c.setConnectTimeout(20000);
            c.setReadTimeout(60000);
        }
        check(c);
        try (InputStream in = c.getInputStream(); OutputStream out = new FileOutputStream(dest)) {
            copy(in, out);
        }
    }

    /**
     * Upload a file's content and return the resulting driveItem. {@code itemPath} addresses the
     * item, e.g. {@code /drives/D/items/I} or {@code /drives/D/items/P:/name.deck:}. A non-null
     * {@code ifMatch} makes Graph answer 412 when the item changed since that eTag; {@code
     * failIfExists} makes it answer 409 when the name is already taken.
     */
    JSONObject upload(String itemPath, File src, String ifMatch, boolean failIfExists) throws IOException {
        long size = src.length();
        if (size <= SIMPLE_UPLOAD_MAX) {
            String query = failIfExists ? "?@microsoft.graph.conflictBehavior=fail" : "";
            HttpURLConnection c = open(itemPath + "/content" + query, "PUT", true);
            if (ifMatch != null) c.setRequestProperty("If-Match", ifMatch);
            c.setRequestProperty("Content-Type", "application/octet-stream");
            c.setDoOutput(true);
            c.setFixedLengthStreamingMode(size);
            try (InputStream in = new FileInputStream(src); OutputStream out = c.getOutputStream()) {
                copy(in, out);
            }
            return json(c);
        }

        HttpURLConnection session = open(itemPath + "/createUploadSession", "POST", true);
        if (ifMatch != null) session.setRequestProperty("If-Match", ifMatch);
        String body;
        try {
            body = new JSONObject().put("item", new JSONObject()
                    .put("@microsoft.graph.conflictBehavior", failIfExists ? "fail" : "replace")).toString();
        } catch (org.json.JSONException e) {
            throw new IOException(e);
        }
        session.setRequestProperty("Content-Type", "application/json");
        session.setDoOutput(true);
        try (OutputStream out = session.getOutputStream()) {
            out.write(body.getBytes(StandardCharsets.UTF_8));
        }
        String uploadUrl = json(session).optString("uploadUrl");

        byte[] buffer = new byte[CHUNK];
        try (RandomAccessFile in = new RandomAccessFile(src, "r")) {
            long offset = 0;
            while (true) {
                int count = in.read(buffer);
                if (count <= 0) throw new IOException("Upload ended before Graph confirmed it");
                // The upload URL is pre-authenticated; Graph rejects an Authorization header on it.
                HttpURLConnection c = (HttpURLConnection) new URL(uploadUrl).openConnection();
                c.setRequestMethod("PUT");
                c.setDoOutput(true);
                c.setFixedLengthStreamingMode(count);
                c.setRequestProperty("Content-Range",
                        "bytes " + offset + "-" + (offset + count - 1) + "/" + size);
                try (OutputStream out = c.getOutputStream()) {
                    out.write(buffer, 0, count);
                }
                offset += count;
                JSONObject reply = json(c);
                if (c.getResponseCode() == 200 || c.getResponseCode() == 201) return reply;
            }
        }
    }

    private HttpURLConnection open(String pathOrUrl, String method, boolean auth) throws IOException {
        String url = pathOrUrl.startsWith("https://") ? pathOrUrl : BASE + pathOrUrl;
        HttpURLConnection c = (HttpURLConnection) new URL(url).openConnection();
        c.setRequestMethod(method);
        c.setConnectTimeout(20000);
        c.setReadTimeout(60000);
        if (auth) c.setRequestProperty("Authorization", "Bearer " + token);
        c.setRequestProperty("Accept", "application/json");
        return c;
    }

    private static JSONObject json(HttpURLConnection c) throws IOException {
        check(c);
        try (InputStream in = c.getInputStream()) {
            ByteArrayOutputStream bytes = new ByteArrayOutputStream();
            copy(in, bytes);
            String text = bytes.toString("UTF-8");
            return text.isEmpty() ? new JSONObject() : new JSONObject(text);
        } catch (org.json.JSONException e) {
            throw new IOException("Graph returned invalid JSON", e);
        }
    }

    private static void check(HttpURLConnection c) throws IOException {
        int status = c.getResponseCode();
        if (status >= 200 && status < 300) return;
        String message = "";
        InputStream err = c.getErrorStream();
        if (err != null) {
            try (InputStream in = err) {
                ByteArrayOutputStream bytes = new ByteArrayOutputStream();
                copy(in, bytes);
                JSONObject error = new JSONObject(bytes.toString("UTF-8")).optJSONObject("error");
                if (error != null) message = error.optString("message");
            } catch (Exception ignored) { }
        }
        throw new GraphException(status, message);
    }

    private static void copy(InputStream in, OutputStream out) throws IOException {
        byte[] buffer = new byte[64 * 1024];
        int count;
        while ((count = in.read(buffer)) != -1) out.write(buffer, 0, count);
    }
}
