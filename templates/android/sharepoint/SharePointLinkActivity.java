package com.artcraft.sharepoint;

import android.app.Activity;
import android.app.AuthenticationRequiredException;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.provider.DocumentsContract;
import android.util.Base64;
import android.util.Log;
import android.view.View;
import android.widget.Button;
import android.widget.FrameLayout;
import android.widget.LinearLayout;
import android.widget.TextView;

import org.json.JSONObject;

import java.nio.charset.StandardCharsets;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Opens a SharePoint file link in the app: a link shared as text, Office's "Open in app"
 * ({@code ms-powerpoint:ofe|u|<url>}, likewise ms-word: and ms-excel:) or the account screen's "Open copied link". Graph's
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
    private TextView warning;
    private Button copyError;
    private String received;
    private String link;
    private Throwable error;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        int pad = (int) (24 * getResources().getDisplayMetrics().density);
        status = new TextView(this);
        status.setTextSize(18);
        copyError = new Button(this);
        copyError.setText("Copy error info");
        copyError.setVisibility(View.GONE);
        copyError.setOnClickListener(v -> copyErrorInfo());
        warning = SharePointSignInActivity.warning(this);
        LinearLayout.LayoutParams gap = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        gap.topMargin = pad / 2;
        LinearLayout layout = new LinearLayout(this);
        layout.setOrientation(LinearLayout.VERTICAL);
        layout.setPadding(pad, pad, pad, pad);
        layout.addView(status);
        layout.addView(copyError);
        layout.addView(warning, gap);
        FrameLayout root = new FrameLayout(this);
        root.setFitsSystemWindows(true);
        root.addView(layout);
        setContentView(root);
        Intent intent = getIntent();
        boolean shared = Intent.ACTION_SEND.equals(intent.getAction());
        String text = shared ? intent.getStringExtra(Intent.EXTRA_TEXT) : intent.getDataString();
        received = intent.getAction() + " " + text;
        // Office links (ms-powerpoint:) can carry the file URL with its spaces unencoded.
        link = linkFrom(shared || text == null ? text : text.replace(" ", "%20"));
        if (link == null) {
            showError("No SharePoint link found in what was shared.", null);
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
        copyError.setVisibility(View.GONE);
        warning.setVisibility(View.VISIBLE);
        new Thread(() -> {
            try {
                SharePointGraph graph = new SharePointGraph(SharePointAuth.token(this));
                String share = "u!" + Base64.encodeToString(link.getBytes(StandardCharsets.UTF_8),
                        Base64.URL_SAFE | Base64.NO_PADDING | Base64.NO_WRAP);
                JSONObject item = graph.get("/shares/" + share + "/driveItem?$select=id,folder,parentReference");
                if (item.has("folder")) {
                    showError("This link points to a folder. Share a link to a file.", null);
                    return;
                }
                String drive = item.getJSONObject("parentReference").getString("driveId");
                Uri document = DocumentsContract.buildDocumentUri(SharePointAuth.authority(this),
                        "item:" + drive + ":" + item.getString("id"));
                Intent view = getPackageManager().getLaunchIntentForPackage(getPackageName())
                        .setAction(Intent.ACTION_VIEW)
                        .setData(document);
                // Download while the warning is up; the provider hands this copy to the app.
                runOnUiThread(() -> status.setText("Downloading " + link + " …"));
                getContentResolver().openFileDescriptor(document, "r").close();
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
                showError((e.status == 403 || e.status == 404
                        ? "This link doesn't point to a SharePoint file your account can open.\n\n"
                        : "") + e.getMessage(), e);
            } catch (Exception e) {
                Log.w(TAG, "Could not resolve " + link, e);
                showError("SharePoint error: " + e.getMessage(), e);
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

    private void showError(String message, Throwable e) {
        runOnUiThread(() -> {
            error = e;
            status.setText(message);
            copyError.setVisibility(View.VISIBLE);
            warning.setVisibility(View.GONE);
        });
    }

    /** What the app was called with, the link taken from it and the error, for a bug report. */
    private void copyErrorInfo() {
        StringBuilder info = new StringBuilder()
                .append("Received: ").append(received)
                .append("\nLink: ").append(link)
                .append("\nMessage: ").append(status.getText());
        if (error != null) info.append("\nError: ").append(Log.getStackTraceString(error));
        getSystemService(ClipboardManager.class)
                .setPrimaryClip(ClipData.newPlainText("__APP_TITLE__ SharePoint error", info));
        copyError.setText("Copied");
    }
}
