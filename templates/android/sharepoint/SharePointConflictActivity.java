package com.artcraft.sharepoint;

import android.app.Activity;
import android.content.Context;
import android.content.Intent;
import android.content.res.ColorStateList;
import android.graphics.Color;
import android.graphics.Typeface;
import android.os.Bundle;
import android.util.Log;
import android.view.ViewGroup;
import android.widget.Button;
import android.widget.LinearLayout;
import android.widget.ScrollView;
import android.widget.TextView;

import org.json.JSONObject;

import java.io.File;

/**
 * Shown when a save was refused because the file changed on SharePoint after it was opened
 * (Graph 412). The provider keeps a copy of the refused save; "Overwrite" uploads it without
 * the eTag check, replacing the SharePoint version.
 */
public class SharePointConflictActivity extends Activity {
    static final String EXTRA_ITEM = "item";
    static final String EXTRA_FILE = "file";
    /** The app's working copy and its modified time when the save was refused. */
    static final String EXTRA_COPY = "copy";
    static final String EXTRA_COPY_STAMP = "copyStamp";
    private static final String TAG = "SharePointConflict";

    private TextView status;
    private Button overwrite;
    private Button keep;
    private File pending;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        float dp = getResources().getDisplayMetrics().density;
        int pad = (int) (24 * dp);
        LinearLayout layout = new LinearLayout(this);
        layout.setOrientation(LinearLayout.VERTICAL);
        layout.setPadding(pad, pad, pad, pad);
        ScrollView root = new ScrollView(this);
        root.setFitsSystemWindows(true);
        root.addView(layout);

        pending = new File(getIntent().getStringExtra(EXTRA_FILE));
        TextView title = new TextView(this);
        title.setText("Changed on SharePoint");
        title.setTextSize(26);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        status = new TextView(this);
        status.setTextSize(16);
        status.setPadding(0, (int) (8 * dp), 0, 0);
        status.setText("The file changed on SharePoint after you opened it, "
                + "so your save was not uploaded.\n\n"
                + "Overwrite replaces the SharePoint version with yours: the other changes disappear from the file "
                + "(SharePoint's version history still has them).\n\n"
                + "Or keep the SharePoint version and save your edits under a new name.");
        overwrite = new Button(this);
        overwrite.setText("Overwrite SharePoint version");
        overwrite.setAllCaps(false);
        overwrite.setTextSize(17);
        overwrite.setBackgroundTintList(ColorStateList.valueOf(0xFFC42B1C));
        overwrite.setTextColor(Color.WHITE);
        overwrite.setOnClickListener(v -> overwrite());
        keep = new Button(this);
        keep.setText("Don't overwrite");
        keep.setAllCaps(false);
        keep.setTextSize(17);
        keep.setOnClickListener(v -> finish());

        layout.addView(title);
        layout.addView(status);
        LinearLayout.LayoutParams gap = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        gap.topMargin = (int) (16 * dp);
        layout.addView(overwrite, gap);
        layout.addView(keep, gap);
        setContentView(root);
    }

    private void overwrite() {
        overwrite.setEnabled(false);
        keep.setEnabled(false);
        status.setText("Uploading…");
        String itemKey = getIntent().getStringExtra(EXTRA_ITEM);
        new Thread(() -> {
            try {
                String[] key = itemKey.split(":", 3);
                JSONObject item = new SharePointGraph(SharePointAuth.token(this))
                        .upload("/drives/" + key[1] + "/items/" + key[2], pending, null, false);
                getSharedPreferences(SharePointAuth.PREFS, Context.MODE_PRIVATE).edit()
                        .putString("etag:" + itemKey, item.optString("eTag")).remove("offered:" + itemKey).apply();
                SharePointProvider.recordCopy(this, new File(getIntent().getStringExtra(EXTRA_COPY)),
                        getIntent().getLongExtra(EXTRA_COPY_STAMP, 0));
                Log.i(TAG, "Overwrote " + itemKey + " with " + pending.length() + " bytes");
                runOnUiThread(() -> {
                    status.setText("Saved. Your version replaced the one on SharePoint.");
                    keep.setText("Close");
                    keep.setEnabled(true);
                });
            } catch (Exception e) {
                Log.w(TAG, "Overwrite failed", e);
                runOnUiThread(() -> {
                    status.setText("Overwrite failed: " + e.getMessage());
                    overwrite.setEnabled(true);
                    keep.setEnabled(true);
                });
            }
        }, "sharepoint-overwrite").start();
    }

    @Override
    protected void onDestroy() {
        super.onDestroy();
        if (isFinishing()) pending.delete();
    }
}
