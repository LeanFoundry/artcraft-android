package com.artcraft.sharepoint;

import android.app.Activity;
import android.app.AuthenticationRequiredException;
import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.provider.DocumentsContract;
import android.util.Base64;
import android.util.Log;
import android.widget.FrameLayout;
import android.widget.TextView;

import org.json.JSONObject;

import java.nio.charset.StandardCharsets;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Opens a SharePoint file link in the app: a link shared as text, Office's "Open in app"
 * ({@code ms-powerpoint:ofe|u|<url>}) or the account screen's "Open copied link". Graph's
 * /shares API turns the link into a drive item, which opens through {@link SharePointProvider}
 * like a file chosen in the file picker, so saving writes it back to SharePoint.
 */
public class SharePointLinkActivity extends Activity {
    private static final String TAG = "SharePointLink";
    private static final int SIGN_IN = 1;
    // Office URI schemes put the file URL after "|u|"; further arguments follow another "|".
    // Office's ms-powerpoint: links end the URL at "|", which desktop pages send encoded as %7C.
    private static final Pattern LINK = Pattern.compile("https://(?:(?!%7[Cc])[^\\s|])+");

    private TextView status;
    private String link;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        int pad = (int) (24 * getResources().getDisplayMetrics().density);
        status = new TextView(this);
        status.setTextSize(18);
        status.setPadding(pad, pad, pad, pad);
        FrameLayout root = new FrameLayout(this);
        root.setFitsSystemWindows(true);
        root.addView(status);
        setContentView(root);
        Intent intent = getIntent();
        String text = Intent.ACTION_SEND.equals(intent.getAction())
                ? intent.getStringExtra(Intent.EXTRA_TEXT) : intent.getDataString();
        link = linkFrom(text);
        if (link == null) {
            status.setText("No SharePoint link found in what was shared.");
        } else {
            open();
        }
    }

    /** The first https URL in {@code text}, or null. */
    static String linkFrom(String text) {
        if (text == null) return null;
        Matcher m = LINK.matcher(text);
        return m.find() ? m.group() : null;
    }

    private void open() {
        status.setText("Opening " + link + " …");
        new Thread(() -> {
            try {
                SharePointGraph graph = new SharePointGraph(SharePointAuth.token(this));
                String share = "u!" + Base64.encodeToString(link.getBytes(StandardCharsets.UTF_8),
                        Base64.URL_SAFE | Base64.NO_PADDING | Base64.NO_WRAP);
                JSONObject item = graph.get("/shares/" + share + "/driveItem?$select=id,folder,parentReference");
                if (item.has("folder")) {
                    show("This link points to a folder. Share a link to a file.");
                    return;
                }
                String drive = item.getJSONObject("parentReference").getString("driveId");
                Uri document = DocumentsContract.buildDocumentUri(SharePointAuth.authority(this),
                        "item:" + drive + ":" + item.getString("id"));
                Intent view = getPackageManager().getLaunchIntentForPackage(getPackageName())
                        .setAction(Intent.ACTION_VIEW)
                        .setData(document);
                runOnUiThread(() -> {
                    startActivity(view);
                    finish();
                });
            } catch (AuthenticationRequiredException e) {
                runOnUiThread(() -> {
                    status.setText("Sign in to SharePoint to open the link.");
                    startActivityForResult(new Intent(this, SharePointSignInActivity.class), SIGN_IN);
                });
            } catch (SharePointGraph.GraphException e) {
                Log.w(TAG, "Could not resolve " + link, e);
                show((e.status == 403 || e.status == 404
                        ? "This link doesn't point to a SharePoint file your account can open.\n\n"
                        : "") + e.getMessage());
            } catch (Exception e) {
                Log.w(TAG, "Could not resolve " + link, e);
                show("SharePoint error: " + e.getMessage());
            }
        }, "sharepoint-link").start();
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        if (requestCode != SIGN_IN) return;
        if (resultCode == RESULT_OK) {
            open();
        } else {
            status.setText("Not signed in to SharePoint.");
        }
    }

    private void show(String message) {
        runOnUiThread(() -> status.setText(message));
    }
}
