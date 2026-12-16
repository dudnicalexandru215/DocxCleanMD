package io.github.dudnicalexandru215.docxcleanmd;

import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.provider.OpenableColumns;
import android.util.Base64;
import androidx.core.content.IntentCompat;
import com.getcapacitor.JSObject;
import com.getcapacitor.Logger;
import com.getcapacitor.Plugin;
import com.getcapacitor.annotation.CapacitorPlugin;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;

/**
 * Documentul trimis aplicației din altă aplicație („Deschide cu” sau „Trimite”).
 * Octeții ajung în pagină ca evenimentul "fileOpened" {name, data (base64)}.
 * Evenimentul se păstrează până îl ascultă pagina: la pornire, intentul vine
 * înainte ca Python să fie încărcat.
 */
@CapacitorPlugin(name = "IncomingFile")
public class IncomingFilePlugin extends Plugin {

    // un document de lucrare are câțiva MB; limita apără de fișiere greșite uriașe
    private static final int MAX_BYTES = 30 * 1024 * 1024;

    void handle(Intent intent) {
        if (intent == null) {
            return;
        }
        Uri uri = null;
        if (Intent.ACTION_VIEW.equals(intent.getAction())) {
            uri = intent.getData();
        } else if (Intent.ACTION_SEND.equals(intent.getAction())) {
            // IntentCompat: forma nouă a lui getParcelableExtra există doar de la Android 13
            uri = IntentCompat.getParcelableExtra(intent, Intent.EXTRA_STREAM, Uri.class);
        }
        if (uri == null) {
            return;
        }
        JSObject event = new JSObject();
        if (!isForeignContent(uri)) {
            // altă aplicație ar putea cere așa să citim fișierele noastre private
            Logger.warn("IncomingFile", "URI respins: " + uri.getScheme() + "://" + uri.getAuthority());
            event.put("error", "Documentul primit nu poate fi deschis.");
            notifyListeners("fileOpened", event, true);
            return;
        }
        try {
            event.put("name", displayName(uri));
            event.put("data", Base64.encodeToString(readAll(uri), Base64.NO_WRAP));
        } catch (IOException e) {
            Logger.error("IncomingFile", "Nu am putut citi documentul primit", e);
            event.put("error", "Nu am putut deschide documentul primit.");
        }
        notifyListeners("fileOpened", event, true);
    }

    /** Doar content:// de la alt furnizor decât al nostru (FileProvider-ul aplicației). */
    private boolean isForeignContent(Uri uri) {
        if (!"content".equals(uri.getScheme()) || uri.getAuthority() == null) {
            return false;
        }
        String own = getContext().getPackageName();
        return !uri.getAuthority().equals(own) && !uri.getAuthority().startsWith(own + ".");
    }

    private String displayName(Uri uri) {
        String name = null;
        try (Cursor c = getContext().getContentResolver().query(uri, null, null, null, null)) {
            if (c != null && c.moveToFirst()) {
                int col = c.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                if (col >= 0) {
                    name = c.getString(col);
                }
            }
        }
        if (name == null || name.isEmpty()) {
            name = uri.getLastPathSegment();
        }
        // numai numele, fără foldere: vine din altă aplicație
        name = name == null ? "document.docx" : name.replaceAll(".*[/\\\\]", "");
        return name.toLowerCase().endsWith(".docx") ? name : name + ".docx";
    }

    private byte[] readAll(Uri uri) throws IOException {
        try (InputStream in = getContext().getContentResolver().openInputStream(uri)) {
            if (in == null) {
                throw new IOException("fără conținut");
            }
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buffer = new byte[64 * 1024];
            int n;
            while ((n = in.read(buffer)) != -1) {
                out.write(buffer, 0, n);
                if (out.size() > MAX_BYTES) {
                    throw new IOException("fișier prea mare");
                }
            }
            byte[] bytes = out.toByteArray();
            // un .docx e o arhivă ZIP: primii octeți sunt P K 03 04
            if (bytes.length < 4 || bytes[0] != 'P' || bytes[1] != 'K' || bytes[2] != 3 || bytes[3] != 4) {
                throw new IOException("nu e un document .docx");
            }
            return bytes;
        }
    }
}
