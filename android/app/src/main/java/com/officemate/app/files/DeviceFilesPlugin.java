package com.officemate.app.files;

import android.content.Intent;
import android.net.Uri;
import android.os.Build;
import android.os.Environment;
import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import java.io.File;

/** Lists the office documents stored on the phone (needs "All files access" on Android 11+). */
@CapacitorPlugin(name = "DeviceFiles")
public class DeviceFilesPlugin extends Plugin {
    private static final String[] EXTS = { "doc", "docx", "odt", "rtf", "txt", "md", "xls", "xlsx", "xlsm", "csv", "tsv", "ods", "ppt", "pptx", "odp", "pdf" };
    private static final int MAX_FILES = 6000, MAX_DEPTH = 12;

    private boolean granted() {
        if (Build.VERSION.SDK_INT >= 30) return Environment.isExternalStorageManager();
        return getContext().checkSelfPermission("android.permission.READ_EXTERNAL_STORAGE") == 0;
    }

    @PluginMethod
    public void status(PluginCall call) {
        JSObject r = new JSObject();
        r.put("granted", granted());
        r.put("sdk", Build.VERSION.SDK_INT);
        File root = Environment.getExternalStorageDirectory();
        r.put("root", root == null ? "" : root.getAbsolutePath());
        call.resolve(r);
    }

    @PluginMethod
    public void requestAccess(PluginCall call) {
        try {
            if (Build.VERSION.SDK_INT >= 30) {
                try {
                    getContext().startActivity(new Intent("android.settings.MANAGE_APP_ALL_FILES_ACCESS_PERMISSION", Uri.parse("package:" + getContext().getPackageName())).addFlags(0x10000000));
                } catch (Exception e) {
                    getContext().startActivity(new Intent("android.settings.MANAGE_ALL_FILES_ACCESS_PERMISSION").addFlags(0x10000000));
                }
            } else {
                getActivity().requestPermissions(new String[] { "android.permission.READ_EXTERNAL_STORAGE", "android.permission.WRITE_EXTERNAL_STORAGE" }, 4711);
            }
            call.resolve();
        } catch (Exception e) {
            call.reject("Could not open the permission screen: " + e.getMessage());
        }
    }

    @PluginMethod
    public void scan(final PluginCall call) {
        if (!granted()) { call.reject("NO_PERMISSION"); return; }
        new Thread(new Runnable() {
            public void run() {
                try {
                    File root = Environment.getExternalStorageDirectory();
                    JSArray out = new JSArray();
                    int[] count = new int[] { 0 };
                    walk(root, root, 0, out, count);
                    JSObject r = new JSObject();
                    r.put("files", out);
                    r.put("root", root.getAbsolutePath());
                    call.resolve(r);
                } catch (Throwable t) {
                    call.reject("Scan failed: " + t.getMessage());
                }
            }
        }).start();
    }

    private static boolean wanted(String name) {
        int dot = name.lastIndexOf('.');
        if (dot < 1) return false;
        String ext = name.substring(dot + 1).toLowerCase();
        for (String e : EXTS) if (e.equals(ext)) return true;
        return false;
    }

    private void walk(File root, File dir, int depth, JSArray out, int[] count) {
        if (depth > MAX_DEPTH || count[0] >= MAX_FILES) return;
        File[] list = dir.listFiles();
        if (list == null) return;
        for (File f : list) {
            if (count[0] >= MAX_FILES) return;
            String n = f.getName();
            if (n.startsWith(".")) continue;
            if (f.isDirectory()) {
                if (depth == 0 && n.equals("Android")) { // only Android/media (WhatsApp, Telegram documents live there)
                    File media = new File(f, "media");
                    if (media.isDirectory()) walk(root, media, depth + 2, out, count);
                    continue;
                }
                walk(root, f, depth + 1, out, count);
            } else if (wanted(n) && f.length() > 0) {
                JSObject o = new JSObject();
                o.put("path", f.getAbsolutePath());
                o.put("name", n);
                o.put("size", f.length());
                o.put("mtime", f.lastModified());
                String parent = f.getParentFile() == null ? "" : f.getParentFile().getAbsolutePath();
                String rp = root.getAbsolutePath();
                o.put("folder", parent.startsWith(rp) ? parent.substring(rp.length()) : parent);
                out.put(o);
                count[0]++;
            }
        }
    }
}
