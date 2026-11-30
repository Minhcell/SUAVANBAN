package io.github.minhcell.suavanban;

import android.app.Activity;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.database.Cursor;
import android.graphics.Color;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.view.View;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import androidx.core.content.FileProvider;
import androidx.webkit.WebViewAssetLoader;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;

public class MainActivity extends Activity {
    private static final int REQ_OPEN = 11, REQ_SAVE_AS = 12, REQ_CHOOSER = 13;
    private static final String START = "https://appassets.androidplatform.net/assets/www/index.html";

    private WebView web;
    private final Handler ui = new Handler(Looper.getMainLooper());
    private SharedPreferences prefs;
    private boolean pageReady = false;

    // file chờ JS lấy
    private volatile String pendingB64, pendingName, pendingUri;
    private volatile boolean hasPending = false;
    // dữ liệu chờ ghi khi người dùng chọn nơi lưu
    private byte[] saveAsBytes;
    private String saveAsName;
    private ValueCallback<Uri[]> chooserCb;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        prefs = getSharedPreferences("svb", MODE_PRIVATE);
        getWindow().setStatusBarColor(Color.parseColor("#1F5FBF"));

        final WebViewAssetLoader loader = new WebViewAssetLoader.Builder()
                .addPathHandler("/assets/", new WebViewAssetLoader.AssetsPathHandler(this)).build();
        web = new WebView(this);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(true);
        s.setTextZoom(100);
        s.setSupportZoom(false);
        web.setWebChromeClient(new WebChromeClient() {
            // <input type=file> (chèn ảnh)
            @Override
            public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> cb, FileChooserParams p) {
                if (chooserCb != null) chooserCb.onReceiveValue(null);
                chooserCb = cb;
                Intent i = new Intent(Intent.ACTION_GET_CONTENT);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                String[] acc = p.getAcceptTypes();
                String type = "*/*";
                if (acc != null && acc.length > 0 && acc[0] != null && acc[0].startsWith("image")) type = "image/*";
                i.setType(type);
                try { startActivityForResult(i, REQ_CHOOSER); }
                catch (Exception e) { chooserCb = null; return false; }
                return true;
            }
        });
        web.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView v, WebResourceRequest r) {
                return loader.shouldInterceptRequest(r.getUrl());
            }
            @Override
            public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
                Uri u = r.getUrl();
                if ("appassets.androidplatform.net".equals(u.getHost())) return false;
                try { startActivity(new Intent(Intent.ACTION_VIEW, u)); } catch (Exception ignored) {}
                return true;
            }
            @Override
            public void onPageFinished(WebView v, String url) {
                if (url.startsWith(START)) { pageReady = true; if (hasPending) js("onNativeOpened()"); }
            }
        });
        web.addJavascriptInterface(new Bridge(), "Android");
        setContentView(web);
        web.loadUrl(START);
        handleIntent(getIntent());
    }

    @Override
    protected void onNewIntent(Intent i) { super.onNewIntent(i); handleIntent(i); }

    private void handleIntent(Intent i) {
        if (i == null) return;
        Uri u = null;
        String a = i.getAction();
        if (Intent.ACTION_VIEW.equals(a) || Intent.ACTION_EDIT.equals(a)) u = i.getData();
        else if (Intent.ACTION_SEND.equals(a)) {
            u = i.getParcelableExtra(Intent.EXTRA_STREAM);
            if (u == null) {
                String t = i.getStringExtra(Intent.EXTRA_TEXT);
                if (t != null) { deliver("van_ban.txt", Base64.encodeToString(t.getBytes(java.nio.charset.StandardCharsets.UTF_8), Base64.NO_WRAP), ""); return; }
            }
        }
        if (u != null) readUri(u, false);
    }

    private void js(final String code) { ui.post(() -> web.evaluateJavascript(code, null)); }
    private static String q(String s) { return JSONObject.quote(s == null ? "" : s); }
    private void err(String m) { js("onNativeError(" + q(m) + ")"); }

    private void deliver(String name, String b64, String uri) {
        pendingName = name; pendingB64 = b64; pendingUri = uri; hasPending = true;
        if (pageReady) js("onNativeOpened()");
    }

    // ===== Đọc file =====
    private void readUri(final Uri u, final boolean persist) {
        if (pageReady) js("onNativeLoading('Đang đọc file…')");
        new Thread(() -> {
            try {
                if (persist) {
                    try { getContentResolver().takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION); }
                    catch (Exception e) {
                        try { getContentResolver().takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION); } catch (Exception ignored) {}
                    }
                }
                String name = nameOf(u);
                byte[] data;
                try (InputStream in = getContentResolver().openInputStream(u)) {
                    if (in == null) throw new Exception("Không mở được file");
                    ByteArrayOutputStream bo = new ByteArrayOutputStream();
                    byte[] buf = new byte[1 << 16]; int n;
                    while ((n = in.read(buf)) > 0) {
                        bo.write(buf, 0, n);
                        if (bo.size() > 60 * 1024 * 1024) throw new Exception("File quá lớn (> 60MB)");
                    }
                    data = bo.toByteArray();
                }
                if (persist) addRecent(name, u.toString());
                deliver(name, Base64.encodeToString(data, Base64.NO_WRAP), u.toString());
            } catch (Throwable e) {
                err("Lỗi mở file: " + (e instanceof OutOfMemoryError ? "không đủ bộ nhớ" : e.getMessage()));
            }
        }).start();
    }

    private String nameOf(Uri u) {
        String n = null;
        try (Cursor c = getContentResolver().query(u, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) n = c.getString(0);
        } catch (Exception ignored) {}
        if (n == null) { n = u.getLastPathSegment(); if (n != null && n.contains("/")) n = n.substring(n.lastIndexOf('/') + 1); }
        return n == null ? "tai_lieu" : n;
    }

    // ===== Ghi file =====
    private void writeTo(Uri u, byte[] data) throws Exception {
        OutputStream os;
        try { os = getContentResolver().openOutputStream(u, "wt"); }
        catch (Exception e) { os = getContentResolver().openOutputStream(u, "w"); }
        if (os == null) throw new Exception("Không ghi được");
        try (OutputStream o = os) { o.write(data); }
    }

    private void createDocument(String name, String mime, byte[] data) {
        saveAsBytes = data; saveAsName = name;
        ui.post(() -> {
            Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
            i.addCategory(Intent.CATEGORY_OPENABLE);
            i.setType(mime == null || mime.isEmpty() ? "application/octet-stream" : mime);
            i.putExtra(Intent.EXTRA_TITLE, name);
            try { startActivityForResult(i, REQ_SAVE_AS); } catch (Exception e) { err("Không mở được trình lưu file"); }
        });
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req == REQ_CHOOSER) {
            Uri[] r = (res == RESULT_OK && data != null && data.getData() != null) ? new Uri[]{data.getData()} : null;
            if (chooserCb != null) chooserCb.onReceiveValue(r);
            chooserCb = null;
            return;
        }
        if (res != RESULT_OK || data == null || data.getData() == null) { saveAsBytes = null; js("onNativeError('Đã hủy')"); return; }
        final Uri u = data.getData();
        if (req == REQ_OPEN) readUri(u, true);
        else if (req == REQ_SAVE_AS) {
            try { getContentResolver().takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION); } catch (Exception ignored) {}
            final byte[] b = saveAsBytes; saveAsBytes = null;
            new Thread(() -> {
                try {
                    writeTo(u, b == null ? new byte[0] : b);
                    String n = nameOf(u);
                    addRecent(n, u.toString());
                    js("onNativeSaved(" + q(n) + "," + q(u.toString()) + ")");
                } catch (Throwable e) { err("Lỗi lưu: " + e.getMessage()); }
            }).start();
        }
    }

    // ===== Danh sách gần đây =====
    private synchronized void addRecent(String name, String uri) {
        try {
            JSONArray a = new JSONArray(prefs.getString("recent", "[]")), o = new JSONArray();
            o.put(new JSONObject().put("name", name).put("uri", uri));
            for (int i = 0; i < a.length() && o.length() < 15; i++)
                if (!uri.equals(a.getJSONObject(i).optString("uri"))) o.put(a.getJSONObject(i));
            prefs.edit().putString("recent", o.toString()).apply();
        } catch (Exception ignored) {}
    }

    @Override
    public void onBackPressed() {
        web.evaluateJavascript("window.onBack?onBack():false", v -> { if (!"true".equals(v)) finish(); });
    }

    private class Bridge {
        @JavascriptInterface public void openFile() {
            ui.post(() -> {
                Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                i.setType("*/*");
                i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "application/msword", "application/rtf", "text/rtf", "text/html", "multipart/related",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.ms-excel",
                        "application/vnd.ms-excel.sheet.macroEnabled.12", "text/csv", "text/comma-separated-values", "text/plain",
                        "application/octet-stream"});
                i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
                try { startActivityForResult(i, REQ_OPEN); } catch (Exception e) { err("Không mở được trình chọn file"); }
            });
        }
        @JavascriptInterface public void openUri(String s) { readUri(Uri.parse(s), true); }
        @JavascriptInterface public boolean hasPending() { return hasPending; }
        @JavascriptInterface public String takeName() { return pendingName == null ? "" : pendingName; }
        @JavascriptInterface public String takeUri() { return pendingUri == null ? "" : pendingUri; }
        @JavascriptInterface public String takeB64() {
            String t = pendingB64; pendingB64 = null; hasPending = false; return t == null ? "" : t;
        }
        // ghi đè file đang mở; không ghi được thì hỏi nơi lưu mới
        @JavascriptInterface public void saveToUri(final String uri, final String b64) {
            final byte[] data = Base64.decode(b64, Base64.DEFAULT);
            new Thread(() -> {
                Uri u = Uri.parse(uri);
                try {
                    writeTo(u, data);
                    js("onNativeSaved(" + q(nameOf(u)) + "," + q(uri) + ")");
                } catch (Throwable e) {
                    js("onNativeLoading('Không ghi đè được file gốc – chọn nơi lưu mới…')");
                    String n = nameOf(u);
                    createDocument(n, "application/octet-stream", data);
                }
            }).start();
        }
        @JavascriptInterface public void saveAs(String name, String mime, String b64) {
            createDocument(name, mime, Base64.decode(b64, Base64.DEFAULT));
        }
        @JavascriptInterface public void share(final String name, final String mime, final String b64) {
            new Thread(() -> {
                try {
                    File dir = new File(getCacheDir(), "share");
                    if (!dir.exists()) dir.mkdirs();
                    File[] old = dir.listFiles(); if (old != null) for (File f : old) f.delete();
                    File f = new File(dir, name.replaceAll("[\\\\/:*?\"<>|]", "_"));
                    try (FileOutputStream o = new FileOutputStream(f)) { o.write(Base64.decode(b64, Base64.DEFAULT)); }
                    Uri u = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".files", f);
                    Intent i = new Intent(Intent.ACTION_SEND);
                    i.setType(mime);
                    i.putExtra(Intent.EXTRA_STREAM, u);
                    i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    ui.post(() -> { try { startActivity(Intent.createChooser(i, "Gửi file")); } catch (Exception e) { err("Không chia sẻ được"); } });
                } catch (Throwable e) { err("Lỗi chia sẻ: " + e.getMessage()); }
            }).start();
        }
        @JavascriptInterface public void print(final String name) {
            ui.post(() -> {
                try {
                    PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                    PrintDocumentAdapter ad = web.createPrintDocumentAdapter(name);
                    pm.print(name, ad, new PrintAttributes.Builder().setMediaSize(PrintAttributes.MediaSize.ISO_A4).build());
                } catch (Exception e) { err("Không in được: " + e.getMessage()); }
            });
        }
        @JavascriptInterface public String recentList() { return prefs.getString("recent", "[]"); }
        @JavascriptInterface public void clearRecent() { prefs.edit().putString("recent", "[]").apply(); }
        @JavascriptInterface public void copy(String t) {
            ui.post(() -> {
                ClipboardManager cm = (ClipboardManager) getSystemService(Context.CLIPBOARD_SERVICE);
                if (cm != null) cm.setPrimaryClip(ClipData.newPlainText("text", t));
            });
        }
        @JavascriptInterface public String paste() {
            try {
                ClipboardManager cm = (ClipboardManager) getSystemService(Context.CLIPBOARD_SERVICE);
                if (cm == null || !cm.hasPrimaryClip()) return "";
                ClipData c = cm.getPrimaryClip();
                if (c == null || c.getItemCount() == 0) return "";
                CharSequence t = c.getItemAt(0).coerceToText(MainActivity.this);
                return t == null ? "" : t.toString();
            } catch (Exception e) { return ""; }
        }
        @JavascriptInterface public String version() {
            try { return getPackageManager().getPackageInfo(getPackageName(), 0).versionName; } catch (Exception e) { return "?"; }
        }
        @JavascriptInterface public void exit() { ui.post(MainActivity.this::finishAndRemoveTask); }
    }
}
