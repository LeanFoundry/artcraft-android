package com.artcraft.sharepoint;

import java.io.File;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * The tenant's Entra app registration, read from {@link #FILE}: a JSON object with
 * {@code client_id} and {@code tenant_id}. The IDs are not secret (a public client has none), so
 * one APK serves every tenant and the file sets which one it signs in to. Plain Java, so the JVM
 * tests can run it.
 */
final class SharePointConfig {
    static final File FILE = new File("/storage/emulated/0/ArtCraft/SharePoint/com.artcraft.sharepoint.json");
    static final String EXAMPLE = "{ \"client_id\": \"<Entra application ID>\", \"tenant_id\": \"<Entra tenant ID>\" }";
    private static final Pattern GUID = Pattern.compile("[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}");

    final String clientId;
    final String tenantId;

    private SharePointConfig(String clientId, String tenantId) {
        this.clientId = clientId;
        this.tenantId = tenantId;
    }

    /** Why SharePoint can't sign in yet; the message tells the user what to fix. */
    static final class NotSetUp extends Exception {
        NotSetUp(String message) {
            super(message);
        }
    }

    /** The IDs in {@code file}. */
    static SharePointConfig read(File file) throws NotSetUp {
        String text;
        try {
            text = new String(Files.readAllBytes(file.toPath()), StandardCharsets.UTF_8);
        } catch (FileNotFoundException | java.nio.file.NoSuchFileException e) {
            throw new NotSetUp("SharePoint is not set up. Create " + file + " containing\n" + EXAMPLE);
        } catch (IOException | SecurityException e) {
            throw new NotSetUp("SharePoint can't read " + file + ". Allow this app All files access. (" + e.getMessage() + ")");
        }
        return parse(text, file);
    }

    static SharePointConfig parse(String json, File file) throws NotSetUp {
        return new SharePointConfig(guid(json, "client_id", file), guid(json, "tenant_id", file));
    }

    private static String guid(String json, String key, File file) throws NotSetUp {
        Matcher m = Pattern.compile("\"" + key + "\"\\s*:\\s*\"([^\"]*)\"").matcher(json);
        if (!m.find()) throw new NotSetUp(file + " has no \"" + key + "\". It should contain\n" + EXAMPLE);
        String value = m.group(1).trim();
        if (!GUID.matcher(value).matches()) throw new NotSetUp(file + ": " + key + " \"" + value + "\" is not a GUID.");
        return value.toLowerCase(java.util.Locale.ROOT);
    }

    /** One string per app registration, to notice when the file switched to another. */
    String key() {
        return clientId + "/" + tenantId;
    }
}
