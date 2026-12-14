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
        FileInfoPlugin.pendingShared = FileInfoPlugin.sharedUri(getIntent());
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
