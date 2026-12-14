package com.officemate.app;

import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.provider.OpenableColumns;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

/** Resolves the real display name of content:// URIs and exposes files shared to the app (ACTION_SEND). */
@CapacitorPlugin(name = "FileInfo")
public class FileInfoPlugin extends Plugin {
    static String pendingShared = null;

    @PluginMethod
    public void getName(PluginCall call) {
        String uri = call.getString("uri");
        JSObject ret = new JSObject();
        String name = null;
        try (Cursor c = getContext().getContentResolver().query(Uri.parse(uri), new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) name = c.getString(0);
        } catch (Exception ignored) {}
        try { ret.put("mime", getContext().getContentResolver().getType(Uri.parse(uri))); } catch (Exception ignored) {}
        ret.put("name", name);
        call.resolve(ret);
    }

    @PluginMethod
    public void takeShared(PluginCall call) {
        JSObject ret = new JSObject();
        ret.put("uri", pendingShared);
        pendingShared = null;
        call.resolve(ret);
    }

    void onShared(String uri) {
        pendingShared = uri;
        JSObject d = new JSObject(); d.put("uri", uri);
        notifyListeners("shared", d, true);
    }

    static String sharedUri(Intent intent) {
        if (intent == null || !Intent.ACTION_SEND.equals(intent.getAction())) return null;
        Uri u = intent.getParcelableExtra(Intent.EXTRA_STREAM);
        return u != null ? u.toString() : null;
    }
}
