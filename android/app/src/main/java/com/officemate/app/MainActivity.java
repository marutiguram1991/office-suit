package com.officemate.app;

import android.content.Intent;
import android.os.Bundle;
import com.getcapacitor.BridgeActivity;
import com.getcapacitor.PluginHandle;

public class MainActivity extends BridgeActivity {
    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(FileInfoPlugin.class);
        registerPlugin(com.officemate.app.files.DeviceFilesPlugin.class);
        super.onCreate(savedInstanceState);
        keepWebViewAboveKeyboard();
        FileInfoPlugin.pendingShared = FileInfoPlugin.sharedUri(getIntent());
    }

    /** Android 15+ is edge-to-edge: Capacitor's inset margins leave out the keyboard (IME), so the
     *  WebView keeps its full height and the keyboard covers what is being typed. Include it. */
    private void keepWebViewAboveKeyboard() {
        if (getBridge() == null) return;
        android.webkit.WebView wv = getBridge().getWebView();
        if (wv == null) return;
        androidx.core.view.ViewCompat.setOnApplyWindowInsetsListener(wv, (v, insets) -> {
            androidx.core.graphics.Insets bars = insets.getInsets(androidx.core.view.WindowInsetsCompat.Type.systemBars() | androidx.core.view.WindowInsetsCompat.Type.displayCutout());
            androidx.core.graphics.Insets ime = insets.getInsets(androidx.core.view.WindowInsetsCompat.Type.ime());
            android.view.ViewGroup.MarginLayoutParams mlp = (android.view.ViewGroup.MarginLayoutParams) v.getLayoutParams();
            mlp.leftMargin = bars.left; mlp.rightMargin = bars.right; mlp.topMargin = bars.top;
            mlp.bottomMargin = Math.max(bars.bottom, ime.bottom);
            v.setLayoutParams(mlp);
            return androidx.core.view.WindowInsetsCompat.CONSUMED;
        });
        androidx.core.view.ViewCompat.requestApplyInsets(wv);
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        String shared = FileInfoPlugin.sharedUri(intent);
        if (shared != null && getBridge() != null) {
            PluginHandle h = getBridge().getPlugin("FileInfo");
            if (h != null) ((FileInfoPlugin) h.getInstance()).onShared(shared);
        }
    }
}
