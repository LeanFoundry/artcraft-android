package com.artcraft.sharepoint;

import android.app.Activity;
import android.content.Context;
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
        ViewGroup.LayoutParams wrap = new ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        layout.addView(status);
        layout.addView(signIn, wrap);
        layout.addView(signOut, wrap);
        setContentView(root);
        refresh();
    }

    private void refresh() {
        signIn.setEnabled(false);
        signOut.setEnabled(false);
        background(() -> {
            IAccount account = SharePointAuth.account(this);
            runOnUiThread(() -> show(account == null ? null : SharePointAuth.username(account)));
        });
    }

    private void show(String username) {
        status.setText(username == null ? "Not signed in to SharePoint." : "Signed in as " + username);
        signIn.setEnabled(username == null);
        signOut.setEnabled(username != null);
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
            runOnUiThread(() -> show(null));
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
