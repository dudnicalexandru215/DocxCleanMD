package io.github.dudnicalexandru215.docxcleanmd;

import android.content.Intent;
import android.os.Bundle;
import androidx.activity.EdgeToEdge;
import com.getcapacitor.BridgeActivity;
import com.getcapacitor.PluginHandle;

public class MainActivity extends BridgeActivity {

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        registerPlugin(IncomingFilePlugin.class);
        super.onCreate(savedInstanceState);
        EdgeToEdge.enable(this);
        passToPage(getIntent());
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        passToPage(intent);   // aplicația era deja deschisă (launchMode singleTask)
    }

    private void passToPage(Intent intent) {
        PluginHandle handle = getBridge().getPlugin("IncomingFile");
        if (handle != null) {
            ((IncomingFilePlugin) handle.getInstance()).handle(intent);
        }
    }
}
