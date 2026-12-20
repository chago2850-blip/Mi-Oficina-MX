// Mi Oficina MX para Android: la misma interfaz de la suite dentro de un WebView. Los archivos de la
// app se sirven desde los assets con un origen https propio (como WebViewAssetLoader), y un puente
// (AndroidOficina) abre, guarda e imprime con los diálogos del sistema. GPL-3.0
package mx.mioficina.app;

import android.app.Activity;
import android.app.AlertDialog;
import android.content.ClipData;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.print.PrintAttributes;
import android.print.PrintManager;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.view.Window;
import android.webkit.JavascriptInterface;
import android.webkit.MimeTypeMap;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.HashMap;
import java.util.Locale;
import java.util.Map;

public class MainActivity extends Activity {
    static final String HOST = "appassets.androidplatform.net";
    static final String ORIGIN = "https://" + HOST;
    static final int REQ_OPEN = 11, REQ_CREATE = 12, REQ_CHOOSER = 13;

    WebView web;
    String pendingId;            // llamada de JavaScript que espera un diálogo
    boolean pendingMulti;
    byte[] pendingBytes;         // contenido que se escribirá al elegir dónde guardar
    String launchUri;            // archivo con el que se abrió la app (Abrir con…)
    ValueCallback<Uri[]> chooserCb;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        requestWindowFeature(Window.FEATURE_NO_TITLE);
        web = new WebView(this);
        setContentView(web);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(false);
        s.setMediaPlaybackRequiresUserGesture(false);
        // la interfaz es de escritorio: se ve completa y se puede ampliar con dos dedos
        s.setUseWideViewPort(true);
        s.setLoadWithOverviewMode(true);
        s.setBuiltInZoomControls(true);
        s.setDisplayZoomControls(false);
        s.setTextZoom(100);
        web.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest req) {
                Uri u = req.getUrl();
                if (!HOST.equals(u.getHost())) return null;
                return asset(u.getPath());
            }
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest req) {
                Uri u = req.getUrl();
                if (HOST.equals(u.getHost())) return false;
                try { startActivity(new Intent(Intent.ACTION_VIEW, u)); } catch (Exception e) { /* sin navegador */ }
                return true;
            }
        });
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> cb, FileChooserParams p) {
                if (chooserCb != null) chooserCb.onReceiveValue(null);
                chooserCb = cb;
                try { startActivityForResult(p.createIntent(), REQ_CHOOSER); } catch (Exception e) { chooserCb = null; return false; }
                return true;
            }
        });
        web.addJavascriptInterface(new Bridge(), "AndroidOficina");
        String start = "/apps/launcher/index.html";
        Intent it = getIntent();
        if (it != null && it.getData() != null) {
            launchUri = it.getData().toString();
            String app = appFor(nameOf(it.getData()));
            if (app != null) start = "/apps/" + app + "/index.html";
        }
        if (state != null) web.restoreState(state); else web.loadUrl(ORIGIN + start);
    }

    @Override
    protected void onNewIntent(Intent it) {
        super.onNewIntent(it);
        if (it.getData() == null) return;
        launchUri = it.getData().toString();
        String app = appFor(nameOf(it.getData()));
        if (app != null) web.loadUrl(ORIGIN + "/apps/" + app + "/index.html");
    }

    @Override
    protected void onSaveInstanceState(Bundle out) { super.onSaveInstanceState(out); web.saveState(out); }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) web.goBack(); else super.onBackPressed();
    }

    static String appFor(String name) {
        if (name == null) return null;
        String n = name.toLowerCase(Locale.ROOT);
        String ext = n.contains(".") ? n.substring(n.lastIndexOf('.') + 1) : "";
        switch (ext) {
            case "docx": case "dotx": case "odt": case "doc": case "rtf": case "txt": case "md": case "html": case "htm": return "escribiente";
            case "xlsx": case "xlsm": case "xltx": case "ods": case "csv": case "tsv": case "xls": return "calcula";
            case "pptx": case "potx": case "odp": return "impresiona";
            case "pdf": return "papelpdf";
            default: return null;
        }
    }

    WebResourceResponse asset(String path) {
        if (path == null || path.equals("/") || path.isEmpty()) path = "/apps/launcher/index.html";
        String p = path.startsWith("/") ? path.substring(1) : path;
        try {
            InputStream in = getAssets().open("www/" + p);
            String ext = p.contains(".") ? p.substring(p.lastIndexOf('.') + 1).toLowerCase(Locale.ROOT) : "";
            String mime;
            switch (ext) {
                case "js": case "mjs": mime = "text/javascript"; break;
                case "css": mime = "text/css"; break;
                case "html": mime = "text/html"; break;
                case "json": mime = "application/json"; break;
                case "svg": mime = "image/svg+xml"; break;
                case "wasm": mime = "application/wasm"; break;
                case "woff2": mime = "font/woff2"; break;
                case "ttf": mime = "font/ttf"; break;
                case "gz": case "bcmap": case "aff": case "dic": mime = "application/octet-stream"; break;
                default: { String m = MimeTypeMap.getSingleton().getMimeTypeFromExtension(ext); mime = m != null ? m : "application/octet-stream"; }
            }
            boolean text = mime.startsWith("text/") || mime.equals("application/json") || mime.equals("image/svg+xml");
            WebResourceResponse r = new WebResourceResponse(mime, text ? "utf-8" : null, in);
            Map<String, String> h = new HashMap<>();
            h.put("Access-Control-Allow-Origin", ORIGIN);
            h.put("Cache-Control", "no-cache");
            r.setResponseHeaders(h);
            return r;
        } catch (Exception e) {
            WebResourceResponse r = new WebResourceResponse("text/plain", "utf-8", null);
            r.setStatusCodeAndReasonPhrase(404, "Not Found");
            return r;
        }
    }

    // ---------------------------------------------------------------- archivos
    String nameOf(Uri u) {
        String n = null;
        try (Cursor c = getContentResolver().query(u, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) n = c.getString(0);
        } catch (Exception e) { /* sin nombre */ }
        if (n == null) n = u.getLastPathSegment();
        return n == null ? "documento" : n;
    }
    byte[] readAll(Uri u) throws Exception {
        try (InputStream in = getContentResolver().openInputStream(u); ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            byte[] buf = new byte[1 << 16]; int k;
            while ((k = in.read(buf)) > 0) out.write(buf, 0, k);
            return out.toByteArray();
        }
    }
    JSONObject fileJson(Uri u) throws Exception {
        JSONObject o = new JSONObject();
        o.put("uri", u.toString());
        o.put("name", nameOf(u));
        o.put("b64", Base64.encodeToString(readAll(u), Base64.NO_WRAP));
        return o;
    }
    void keep(Uri u, boolean write) {
        try { getContentResolver().takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION | (write ? Intent.FLAG_GRANT_WRITE_URI_PERMISSION : 0)); }
        catch (Exception e) {
            try { getContentResolver().takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION); } catch (Exception e2) { /* sin permiso persistente */ }
        }
    }
    void done(String id, String json) {
        if (id == null) return;
        final String js = "window.__ofDone && window.__ofDone(" + JSONObject.quote(id) + "," + (json == null ? "null" : json) + ")";
        runOnUiThread(() -> web.evaluateJavascript(js, null));
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req == REQ_CHOOSER) {
            if (chooserCb != null) chooserCb.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(res, data));
            chooserCb = null;
            return;
        }
        final String id = pendingId; pendingId = null;
        if (res != RESULT_OK || data == null) { pendingBytes = null; done(id, null); return; }
        if (req == REQ_OPEN) {
            final boolean multi = pendingMulti;
            new Thread(() -> {
                try {
                    JSONArray list = new JSONArray();
                    ClipData cd = data.getClipData();
                    if (multi && cd != null) for (int i = 0; i < cd.getItemCount(); i++) { Uri u = cd.getItemAt(i).getUri(); keep(u, false); list.put(fileJson(u)); }
                    else if (data.getData() != null) { Uri u = data.getData(); keep(u, true); list.put(fileJson(u)); }
                    done(id, list.toString());
                } catch (Exception e) { done(id, null); }
            }).start();
        } else if (req == REQ_CREATE) {
            final byte[] bytes = pendingBytes; pendingBytes = null;
            final Uri u = data.getData();
            new Thread(() -> {
                try {
                    keep(u, true);
                    try (OutputStream out = getContentResolver().openOutputStream(u, "wt")) { out.write(bytes); }
                    JSONObject o = new JSONObject(); o.put("uri", u.toString()); o.put("name", nameOf(u));
                    done(id, o.toString());
                } catch (Exception e) { done(id, null); }
            }).start();
        }
    }

    // ---------------------------------------------------------------- puente con JavaScript
    class Bridge {
        @JavascriptInterface public String version() { try { return getPackageManager().getPackageInfo(getPackageName(), 0).versionName; } catch (Exception e) { return ""; } }
        @JavascriptInterface public String takeLaunchUri() { String u = launchUri; launchUri = null; return u; }

        @JavascriptInterface public void open(String id, String mimes, boolean multi) {
            runOnUiThread(() -> {
                pendingId = id; pendingMulti = multi;
                Intent it = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                it.addCategory(Intent.CATEGORY_OPENABLE);
                it.setType("*/*");
                if (mimes != null && !mimes.isEmpty()) it.putExtra(Intent.EXTRA_MIME_TYPES, mimes.split(","));
                if (multi) it.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                it.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
                try { startActivityForResult(it, REQ_OPEN); } catch (Exception e) { pendingId = null; done(id, null); }
            });
        }
        @JavascriptInterface public void read(String id, String uri) {
            new Thread(() -> { try { done(id, fileJson(Uri.parse(uri)).toString()); } catch (Exception e) { done(id, null); } }).start();
        }
        @JavascriptInterface public void create(String id, String name, String mime, String b64) {
            final byte[] bytes = Base64.decode(b64, Base64.DEFAULT);
            runOnUiThread(() -> {
                pendingId = id; pendingBytes = bytes;
                Intent it = new Intent(Intent.ACTION_CREATE_DOCUMENT);
                it.addCategory(Intent.CATEGORY_OPENABLE);
                it.setType(mime == null || mime.isEmpty() ? "application/octet-stream" : mime);
                it.putExtra(Intent.EXTRA_TITLE, name);
                try { startActivityForResult(it, REQ_CREATE); } catch (Exception e) { pendingId = null; pendingBytes = null; done(id, null); }
            });
        }
        @JavascriptInterface public void write(String id, String uri, String b64) {
            new Thread(() -> {
                try {
                    Uri u = Uri.parse(uri);
                    try (OutputStream out = getContentResolver().openOutputStream(u, "wt")) { out.write(Base64.decode(b64, Base64.DEFAULT)); }
                    JSONObject o = new JSONObject(); o.put("uri", uri); o.put("name", nameOf(u));
                    done(id, o.toString());
                } catch (Exception e) { done(id, null); }
            }).start();
        }
        @JavascriptInterface public void print(String title) {
            runOnUiThread(() -> {
                PrintManager pm = (PrintManager) getSystemService(PRINT_SERVICE);
                String t = title == null || title.isEmpty() ? "Mi Oficina MX" : title;
                pm.print(t, web.createPrintDocumentAdapter(t), new PrintAttributes.Builder().build());
            });
        }
        @JavascriptInterface public void confirm(String id, String message, String detail, String buttonsJson) {
            runOnUiThread(() -> {
                try {
                    JSONArray b = new JSONArray(buttonsJson);
                    String[] items = new String[b.length()];
                    for (int i = 0; i < items.length; i++) items[i] = b.getString(i);
                    AlertDialog.Builder d = new AlertDialog.Builder(MainActivity.this).setTitle(message).setCancelable(true);
                    d.setOnCancelListener((x) -> done(id, String.valueOf(items.length - 1)));
                    if (items.length <= 3) {
                        if (detail != null && !detail.isEmpty()) d.setMessage(detail);
                        if (items.length > 0) d.setPositiveButton(items[0], (x, w) -> done(id, "0"));
                        if (items.length == 2) d.setNegativeButton(items[1], (x, w) -> done(id, "1"));
                        if (items.length == 3) { d.setNeutralButton(items[1], (x, w) -> done(id, "1")); d.setNegativeButton(items[2], (x, w) -> done(id, "2")); }
                    } else d.setItems(items, (x, w) -> done(id, String.valueOf(w)));
                    d.show();
                } catch (Exception e) { done(id, "0"); }
            });
        }
        @JavascriptInterface public void openExternal(String url) {
            runOnUiThread(() -> { try { startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url))); } catch (Exception e) { /* sin navegador */ } });
        }
        @JavascriptInterface public void quit() { runOnUiThread(MainActivity.this::finish); }
        @JavascriptInterface public void background() { runOnUiThread(() -> moveTaskToBack(true)); }
    }
}
