package com.artcraft.sharepoint;

import android.app.Activity;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.content.Intent;
import android.content.res.ColorStateList;
import android.graphics.Color;
import android.graphics.Typeface;
import android.graphics.drawable.GradientDrawable;
import android.os.Bundle;
import android.text.SpannableStringBuilder;
import android.text.style.RelativeSizeSpan;
import android.text.style.StyleSpan;
import android.view.View;
import android.view.ViewGroup;
import android.widget.Button;
import android.widget.LinearLayout;
import android.widget.ScrollView;
import android.widget.TextView;

import com.microsoft.identity.client.AuthenticationCallback;
import com.microsoft.identity.client.IAccount;
import com.microsoft.identity.client.IAuthenticationResult;
import com.microsoft.identity.client.SignInParameters;
import com.microsoft.identity.client.exception.MsalException;

/**
 * SharePoint account screen: opened by the file picker's "Sign in" prompt and from the app's
 * settings link in Android's App info (APPLICATION_PREFERENCES).
 */
public class SharePointSignInActivity extends Activity {
    private TextView status;
    private Button signIn;
    private Button signOut;
    private Button openLink;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        float dp = getResources().getDisplayMetrics().density;
        int pad = (int) (24 * dp);
        LinearLayout layout = new LinearLayout(this);
        layout.setOrientation(LinearLayout.VERTICAL);
        layout.setPadding(pad, pad, pad, pad);
        // The system-bar insets go on a wrapper: fitsSystemWindows replaces a view's own padding.
        ScrollView root = new ScrollView(this);
        root.setFitsSystemWindows(true);
        root.addView(layout);

        TextView title = new TextView(this);
        title.setText("SharePoint");
        title.setTextSize(26);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        status = new TextView(this);
        status.setTextSize(16);
        status.setPadding(0, (int) (4 * dp), 0, (int) (16 * dp));
        status.setText("Checking SharePoint account…");

        TextView warning = warning(this);

        openLink = button("Open copied link", true, v -> openCopiedLink());
        signIn = button("Sign in", true, v -> signIn());
        signOut = button("Sign out", false, v -> signOut());

        layout.addView(title);
        layout.addView(status);
        layout.addView(warning);
        LinearLayout.LayoutParams gap = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        gap.topMargin = (int) (16 * dp);
        layout.addView(openLink, gap);
        layout.addView(signIn, gap);
        layout.addView(signOut, gap);
        setContentView(root);
        refresh();
    }

    /** The no-live-editing warning box, also shown while a link opens. */
    static TextView warning(Context context) {
        float dp = context.getResources().getDisplayMetrics().density;
        int pad = (int) (18 * dp);
        TextView warning = new TextView(context);
        warning.setText(warningText());
        warning.setTextSize(16);
        warning.setTextColor(0xFF3B2F00);
        warning.setLineSpacing(4 * dp, 1);
        warning.setPadding(pad, pad, pad, pad);
        GradientDrawable box = new GradientDrawable();
        box.setColor(0xFFFFF4CE);
        box.setStroke((int) (2 * dp), 0xFFC19C00);
        box.setCornerRadius(12 * dp);
        warning.setBackground(box);
        return warning;
    }

    private static CharSequence warningText() {
        SpannableStringBuilder text = new SpannableStringBuilder("⚠ No live editing\n");
        text.setSpan(new StyleSpan(Typeface.BOLD), 0, text.length(), 0);
        text.setSpan(new RelativeSizeSpan(1.25f), 0, text.length(), 0);
        text.append("__APP_TITLE__ edits a copy downloaded when you open the file. "
                + "Nothing reaches SharePoint until __SAVES__, and other people's edits don't appear while you work.\n\n"
                + "If anyone changed the file after you opened it (including __OFFICE_APP__'s AutoSave), "
                + "Save stops and asks whether to overwrite their version or keep it (then save yours under a new name). "
                + "Their changes and yours are never merged.");
        return text;
    }

    private Button button(String label, boolean primary, View.OnClickListener click) {
        Button b = new Button(this);
        b.setText(label);
        b.setAllCaps(false);
        b.setTextSize(17);
        b.setMinHeight((int) (52 * getResources().getDisplayMetrics().density));
        if (primary) {
            b.setBackgroundTintList(ColorStateList.valueOf(0xFFD35230));
            b.setTextColor(Color.WHITE);
        }
        b.setOnClickListener(click);
        return b;
    }

    private void refresh() {
        signIn.setEnabled(false);
        signOut.setEnabled(false);
        openLink.setEnabled(false);
        background(() -> {
            IAccount account = SharePointAuth.account(this);
            runOnUiThread(() -> show(account != null, account == null ? null : SharePointAuth.username(account)));
        });
    }

    private void show(boolean signedIn, String username) {
        status.setText(!signedIn ? "Not signed in."
                : username == null ? "Signed in." : "Signed in as " + username);
        signIn.setEnabled(!signedIn);
        signOut.setEnabled(signedIn);
        openLink.setEnabled(signedIn);
        signIn.setVisibility(signedIn ? View.GONE : View.VISIBLE);
        signOut.setVisibility(signedIn ? View.VISIBLE : View.GONE);
        openLink.setVisibility(signedIn ? View.VISIBLE : View.GONE);
    }

    /** Open the SharePoint file link on the clipboard (copied from a browser, Teams or mail). */
    private void openCopiedLink() {
        ClipData clip = getSystemService(ClipboardManager.class).getPrimaryClip();
        CharSequence text = clip == null || clip.getItemCount() == 0 ? null : clip.getItemAt(0).coerceToText(this);
        if (text == null || SharePointLinkActivity.linkFrom(text.toString()) == null) {
            status.setText("Copy a SharePoint file link first.");
            return;
        }
        startActivity(new Intent(this, SharePointLinkActivity.class)
                .setAction(Intent.ACTION_SEND)
                .putExtra(Intent.EXTRA_TEXT, text.toString()));
    }

    private void signIn() {
        signIn.setEnabled(false);
        background(() -> SharePointAuth.app(this).signIn(SignInParameters.builder()
                .withActivity(this)
                .withScopes(SharePointAuth.SCOPES)
                .withCallback(new AuthenticationCallback() {
                    @Override
                    public void onSuccess(IAuthenticationResult result) {
                        String username = SharePointAuth.username(result.getAccount());
                        prefs().edit().putString("username", username).apply();
                        SharePointAuth.notifyRootsChanged(SharePointSignInActivity.this);
                        setResult(RESULT_OK);
                        finish();
                    }

                    @Override
                    public void onError(MsalException e) {
                        runOnUiThread(() -> {
                            status.setText("Sign-in failed: " + e.getMessage());
                            signIn.setEnabled(true);
                        });
                    }

                    @Override
                    public void onCancel() {
                        runOnUiThread(() -> signIn.setEnabled(true));
                    }
                })
                .build()));
    }

    private void signOut() {
        signOut.setEnabled(false);
        background(() -> {
            SharePointAuth.app(this).signOut();
            // The old account's files must not stay readable on the device.
            SharePointProvider.cleanCopies(this, true);
            // Saved eTags and created-file mappings belong to the old account.
            prefs().edit().clear().apply();
            SharePointAuth.notifyRootsChanged(this);
            runOnUiThread(() -> show(false, null));
        });
    }

    private interface Work {
        void run() throws Exception;
    }

    /** MSAL's blocking calls refuse the main thread. */
    private void background(Work work) {
        new Thread(() -> {
            try {
                work.run();
            } catch (Exception e) {
                runOnUiThread(() -> {
                    status.setText("SharePoint error: " + e.getMessage());
                    signIn.setEnabled(true);
                });
            }
        }, "sharepoint-account").start();
    }

    private android.content.SharedPreferences prefs() {
        return getSharedPreferences(SharePointAuth.PREFS, Context.MODE_PRIVATE);
    }
}
