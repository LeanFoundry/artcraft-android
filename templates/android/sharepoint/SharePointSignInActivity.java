package com.artcraft.sharepoint;

import android.app.Activity;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.content.Intent;
import android.os.Bundle;
import android.view.ViewGroup;
import android.widget.Button;
import android.widget.LinearLayout;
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
        int pad = (int) (24 * getResources().getDisplayMetrics().density);
        LinearLayout layout = new LinearLayout(this);
        layout.setOrientation(LinearLayout.VERTICAL);
        layout.setPadding(pad, pad, pad, pad);
        // The system-bar insets go on a wrapper: fitsSystemWindows replaces a view's own padding.
        android.widget.FrameLayout root = new android.widget.FrameLayout(this);
        root.setFitsSystemWindows(true);
        root.addView(layout);
        status = new TextView(this);
        status.setTextSize(18);
        status.setText("Checking SharePoint account…");
        signIn = new Button(this);
        signIn.setText("Sign in");
        signIn.setOnClickListener(v -> signIn());
        signOut = new Button(this);
        signOut.setText("Sign out");
        signOut.setOnClickListener(v -> signOut());
        openLink = new Button(this);
        openLink.setText("Open copied link");
        openLink.setOnClickListener(v -> openCopiedLink());
        ViewGroup.LayoutParams wrap = new ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        layout.addView(status);
        layout.addView(signIn, wrap);
        layout.addView(signOut, wrap);
        layout.addView(openLink, wrap);
        setContentView(root);
        refresh();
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
        status.setText(!signedIn ? "Not signed in to SharePoint."
                : username == null ? "Signed in to SharePoint." : "Signed in as " + username);
        signIn.setEnabled(!signedIn);
        signOut.setEnabled(signedIn);
        openLink.setEnabled(signedIn);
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
