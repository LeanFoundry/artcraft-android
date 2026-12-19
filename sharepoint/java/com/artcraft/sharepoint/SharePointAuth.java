package com.artcraft.sharepoint;

import android.app.PendingIntent;
import android.app.AuthenticationRequiredException;
import android.content.Context;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.content.pm.Signature;
import android.net.Uri;
import android.provider.DocumentsContract;
import android.util.Base64;

import com.microsoft.identity.client.AcquireTokenSilentParameters;
import com.microsoft.identity.client.IAccount;
import com.microsoft.identity.client.IAuthenticationResult;
import com.microsoft.identity.client.ISingleAccountPublicClientApplication;
import com.microsoft.identity.client.PublicClientApplication;
import com.microsoft.identity.client.exception.MsalUiRequiredException;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.File;
import java.io.FileOutputStream;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.security.MessageDigest;
import java.util.Arrays;
import java.util.List;

/**
 * MSAL single-account sign-in for the SharePoint document provider. The client and tenant IDs
 * come from {@link SharePointConfig}'s file, read again each time the app needs them. The
 * redirect URI is derived from the APK's own signing certificate, so any key the APK is signed
 * with works as long as its hash is registered on the Entra app.
 */
public final class SharePointAuth {
    /** The provider's authority; the ArtCraft apps commit saves to it (SafActivity). */
    static final String AUTHORITY = "com.artcraft.sharepoint.documents";
    static final List<String> SCOPES = Arrays.asList(
            "https://graph.microsoft.com/Files.ReadWrite.All",
            "https://graph.microsoft.com/Sites.Read.All");
    static final String PREFS = "artcraft_sharepoint";

    private static ISingleAccountPublicClientApplication app;
    private static SharePointConfig appConfig;

    private SharePointAuth() { }

    /**
     * Blocking; never call on the main thread. Throws {@link SharePointConfig.NotSetUp} without a
     * usable config file. When the file names another app registration than the one last signed
     * in with, that account is signed out and its files forgotten first.
     */
    static synchronized ISingleAccountPublicClientApplication app(Context context) throws Exception {
        SharePointConfig config = SharePointConfig.read(SharePointConfig.FILE);
        if (app != null && config.key().equals(appConfig.key())) return app;
        Context c = context.getApplicationContext();
        android.content.SharedPreferences prefs = c.getSharedPreferences(PREFS, Context.MODE_PRIVATE);
        String previous = prefs.getString("ids", null);
        if (previous != null && !previous.equals(config.key())) {
            String[] ids = previous.split("/", 2);
            try {
                create(c, ids[0], ids[1]).signOut();
            } catch (Exception e) {
                android.util.Log.w("SharePointAuth", "Could not sign out of the previous app registration", e);
            }
            forget(c);
        }
        app = create(c, config.clientId, config.tenantId);
        appConfig = config;
        prefs.edit().putString("ids", config.key()).apply();
        return app;
    }

    private static ISingleAccountPublicClientApplication create(Context c, String clientId, String tenantId) throws Exception {
        JSONObject audience = new JSONObject().put("type", "AzureADMyOrg").put("tenant_id", tenantId);
        JSONObject config = new JSONObject()
                .put("client_id", clientId)
                .put("redirect_uri", redirectUri(c))
                .put("account_mode", "SINGLE")
                .put("broker_redirect_uri_registered", true)
                .put("authorization_user_agent", "DEFAULT")
                .put("authorities", new JSONArray().put(
                        new JSONObject().put("type", "AAD").put("audience", audience).put("default", true)));
        File file = new File(c.getFilesDir(), "msal_config.json");
        try (FileOutputStream out = new FileOutputStream(file)) {
            out.write(config.toString().getBytes(StandardCharsets.UTF_8));
        }
        return PublicClientApplication.createSingleAccountPublicClientApplication(c, file);
    }

    /**
     * After a sign-out: delete the downloaded files, drop the old account's eTags and created-file
     * mappings, and advance the epoch, so each ArtCraft app deletes its copies of the old
     * account's files the next time it starts (SafActivity).
     */
    static void forget(Context context) {
        android.content.SharedPreferences prefs = context.getSharedPreferences(PREFS, Context.MODE_PRIVATE);
        long epoch = prefs.getLong("epoch", 0) + 1;
        String ids = prefs.getString("ids", null);
        SharePointProvider.cleanCache(context, true);
        prefs.edit().clear().putLong("epoch", epoch).putString("ids", ids).commit();
        notifyRootsChanged(context);
    }

    private static String redirectUri(Context c) throws Exception {
        Signature[] signers = c.getPackageManager()
                .getPackageInfo(c.getPackageName(), PackageManager.GET_SIGNING_CERTIFICATES)
                .signingInfo.getApkContentsSigners();
        byte[] sha1 = MessageDigest.getInstance("SHA-1").digest(signers[0].toByteArray());
        String hash = Base64.encodeToString(sha1, Base64.NO_WRAP);
        return "msauth://" + c.getPackageName() + "/" + URLEncoder.encode(hash, "UTF-8");
    }

    /** The signed-in account, or null. Blocking. */
    static IAccount account(Context context) throws Exception {
        try {
            return app(context).getCurrentAccount().getCurrentAccount();
        } catch (SharePointConfig.NotSetUp e) {
            throw signInRequired(context, e.getMessage());
        }
    }

    /**
     * A Graph access token. Blocking. Throws {@link AuthenticationRequiredException} (which
     * DocumentsUI turns into a "Sign in" button) when no account is signed in or the refresh
     * token no longer works.
     */
    static String token(Context context) throws Exception {
        IAccount account = account(context);
        if (account == null) throw signInRequired(context, "Sign in to SharePoint");
        try {
            AcquireTokenSilentParameters params = new AcquireTokenSilentParameters.Builder()
                    .forAccount(account)
                    .fromAuthority("https://login.microsoftonline.com/" + appConfig.tenantId)
                    .withScopes(SCOPES)
                    .build();
            IAuthenticationResult result = app(context).acquireTokenSilent(params);
            // Refresh the root's account line (older builds saved MSAL's placeholder name).
            String name = username(result.getAccount());
            android.content.SharedPreferences prefs = context.getSharedPreferences(PREFS, Context.MODE_PRIVATE);
            if (!java.util.Objects.equals(name, prefs.getString("username", null))) {
                prefs.edit().putString("username", name).apply();
                notifyRootsChanged(context);
            }
            return result.getAccessToken();
        } catch (MsalUiRequiredException e) {
            throw signInRequired(context, "Sign in to SharePoint again");
        }
    }

    /**
     * The account's sign-in name, or null. MSAL's getUsername() returns a placeholder ("Missing
     * from the token response") when the ID token has no preferred_username claim.
     */
    static String username(IAccount account) {
        java.util.Map<String, ?> claims = account.getClaims();
        if (claims != null) {
            for (String key : new String[] {"preferred_username", "upn", "email", "name"}) {
                Object value = claims.get(key);
                if (value instanceof String && !((String) value).isEmpty()) return (String) value;
            }
        }
        String name = account.getUsername();
        return "Missing from the token response".equals(name) ? null : name;
    }

    static AuthenticationRequiredException signInRequired(Context context, String message) {
        Intent intent = new Intent(context, SharePointSignInActivity.class);
        PendingIntent pending = PendingIntent.getActivity(context, 0, intent,
                PendingIntent.FLAG_IMMUTABLE | PendingIntent.FLAG_UPDATE_CURRENT);
        return new AuthenticationRequiredException(new Exception(message), pending);
    }

    /** Tell DocumentsUI the root (its title and contents) changed after sign-in or sign-out. */
    static void notifyRootsChanged(Context context) {
        Uri roots = DocumentsContract.buildRootsUri(AUTHORITY);
        context.getContentResolver().notifyChange(roots, null);
    }
}
