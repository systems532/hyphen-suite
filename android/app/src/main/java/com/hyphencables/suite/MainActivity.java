package com.hyphencables.suite;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.Context;
import android.content.Intent;
import android.graphics.Bitmap;
import android.graphics.Color;
import android.net.ConnectivityManager;
import android.net.NetworkInfo;
import android.net.Uri;
import android.os.Bundle;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.util.Base64;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.webkit.CookieManager;
import android.webkit.JavascriptInterface;
import android.webkit.URLUtil;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.ProgressBar;
import android.widget.Toast;

import androidx.core.content.FileProvider;

import java.io.File;
import java.io.FileOutputStream;

/**
 * Hyphen Suite for Android: a full-screen, app-like shell around the live
 * Hyphen Suite web app. All data and logic stay in the Suite (GitHub Pages +
 * Apps Script), so every update to the Suite reaches the app instantly.
 */
public class MainActivity extends Activity {
    private static final String HOME = "https://systems532.github.io/hyphen-suite/";
    private static final String HOST = "systems532.github.io";
    private static final int FILE_REQ = 41;

    private WebView web;
    private ProgressBar bar;
    private ValueCallback<Uri[]> fileCb;
    private long lastBack = 0;
    private boolean offlineShown = false;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        FrameLayout root = new FrameLayout(this);
        root.setBackgroundColor(Color.WHITE);
        web = new WebView(this);
        root.addView(web, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
        bar = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        bar.setMax(100);
        bar.setIndeterminate(false);
        bar.getProgressDrawable().setTint(Color.parseColor("#2E72FB"));
        FrameLayout.LayoutParams bp = new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, dp(3), Gravity.TOP);
        root.addView(bar, bp);
        setContentView(root);

        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setLoadWithOverviewMode(true);
        s.setUseWideViewPort(true);
        s.setBuiltInZoomControls(false);
        s.setSupportZoom(false);
        s.setMediaPlaybackRequiresUserGesture(false);
        s.setCacheMode(WebSettings.LOAD_DEFAULT);
        s.setUserAgentString(s.getUserAgentString() + " HyphenSuiteApp/" + BuildConfigVersion());
        CookieManager.getInstance().setAcceptCookie(true);
        CookieManager.getInstance().setAcceptThirdPartyCookies(web, true);

        web.addJavascriptInterface(new Bridge(), "HyphenApp");
        web.setWebViewClient(new Client());
        web.setWebChromeClient(new Chrome());
        web.setDownloadListener((url, ua, cd, mime, len) -> download(url, cd, mime));

        if (state != null) web.restoreState(state);
        else web.loadUrl(startUrl(getIntent()));
    }

    private String BuildConfigVersion() {
        try { return getPackageManager().getPackageInfo(getPackageName(), 0).versionName; } catch (Exception e) { return "1"; }
    }

    private int dp(int v) { return Math.round(v * getResources().getDisplayMetrics().density); }

    private String startUrl(Intent i) {
        Uri u = i == null ? null : i.getData();
        if (u != null && HOST.equals(u.getHost())) return u.toString();
        return HOME;
    }

    @Override
    protected void onNewIntent(Intent i) {
        super.onNewIntent(i);
        if (i != null && i.getData() != null) web.loadUrl(startUrl(i));
    }

    @Override
    protected void onSaveInstanceState(Bundle out) { super.onSaveInstanceState(out); web.saveState(out); }

    @Override
    protected void onResume() { super.onResume(); web.onResume(); }

    @Override
    protected void onPause() { web.onPause(); CookieManager.getInstance().flush(); super.onPause(); }

    @Override
    public void onBackPressed() {
        if (offlineShown) { super.onBackPressed(); return; }
        if (web.canGoBack()) { web.goBack(); return; }
        long now = System.currentTimeMillis();
        if (now - lastBack < 2000) { super.onBackPressed(); return; }
        lastBack = now;
        Toast.makeText(this, "Press back again to exit", Toast.LENGTH_SHORT).show();
    }

    private boolean online() {
        ConnectivityManager cm = (ConnectivityManager) getSystemService(Context.CONNECTIVITY_SERVICE);
        NetworkInfo n = cm == null ? null : cm.getActiveNetworkInfo();
        return n != null && n.isConnected();
    }

    /** Opens anything outside the Suite (WhatsApp, phone, Google Sheets/Forms/Drive, maps…) in its own app. */
    private boolean openOutside(Uri u) {
        String sc = u.getScheme() == null ? "" : u.getScheme();
        try {
            Intent i;
            if (sc.equals("intent")) {
                i = Intent.parseUri(u.toString(), Intent.URI_INTENT_SCHEME);
                try { startActivity(i); } catch (ActivityNotFoundException e) {
                    String fb = i.getStringExtra("browser_fallback_url");
                    if (fb != null) startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(fb)));
                }
                return true;
            }
            i = new Intent(Intent.ACTION_VIEW, u);
            i.addCategory(Intent.CATEGORY_BROWSABLE);
            startActivity(i);
        } catch (Exception e) {
            Toast.makeText(this, "No app found to open this link", Toast.LENGTH_SHORT).show();
        }
        return true;
    }

    private class Client extends WebViewClient {
        @Override
        public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
            Uri u = r.getUrl();
            String sc = u.getScheme() == null ? "" : u.getScheme();
            if ((sc.equals("https") || sc.equals("http")) && HOST.equals(u.getHost()) && u.getPath() != null && u.getPath().startsWith("/hyphen-suite")) return false;
            if (sc.equals("about") || sc.equals("data") || sc.equals("blob") || sc.equals("javascript")) return false;
            return openOutside(u);
        }

        @Override
        public void onPageStarted(WebView v, String url, Bitmap f) { bar.setVisibility(View.VISIBLE); }

        @Override
        public void onPageFinished(WebView v, String url) {
            bar.setVisibility(View.GONE);
            if (url != null && url.startsWith("http")) offlineShown = false;
            // window.print() does nothing inside a WebView: route it to Android printing (Save as PDF works too).
            v.evaluateJavascript("(function(){if(window.__hsApp)return;window.__hsApp=1;window.print=function(){HyphenApp.print(document.title||'Hyphen Suite');};document.documentElement.classList.add('in-app');})();", null);
        }

        @Override
        public void onReceivedError(WebView v, WebResourceRequest r, WebResourceError e) {
            if (r.isForMainFrame()) showOffline();
        }
    }

    private void showOffline() {
        offlineShown = true;
        web.loadUrl("file:///android_asset/offline.html");
    }

    private class Chrome extends WebChromeClient {
        @Override
        public void onProgressChanged(WebView v, int p) {
            bar.setProgress(p);
            bar.setVisibility(p >= 100 ? View.GONE : View.VISIBLE);
        }

        @Override
        public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> cb, FileChooserParams p) {
            if (fileCb != null) fileCb.onReceiveValue(null);
            fileCb = cb;
            Intent pick = p.createIntent();
            if (p.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE) pick.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
            try { startActivityForResult(Intent.createChooser(pick, "Choose file"), FILE_REQ); }
            catch (ActivityNotFoundException e) { fileCb = null; return false; }
            return true;
        }
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        if (req == FILE_REQ && fileCb != null) {
            Uri[] out = null;
            if (res == RESULT_OK && data != null) {
                ClipData clip = data.getClipData();
                if (clip != null) {
                    out = new Uri[clip.getItemCount()];
                    for (int k = 0; k < clip.getItemCount(); k++) out[k] = clip.getItemAt(k).getUri();
                } else if (data.getData() != null) out = new Uri[]{data.getData()};
            }
            fileCb.onReceiveValue(out);
            fileCb = null;
            return;
        }
        super.onActivityResult(req, res, data);
    }

    /** Downloads: images/PDFs made in the Suite (flow-chart PNG etc.) are handed to Android's share sheet so they can be saved or sent on WhatsApp. */
    private void download(String url, String cd, String mime) {
        String name = URLUtil.guessFileName(url, cd, mime);
        if (url.startsWith("blob:")) {
            String js = "(async()=>{try{const b=await (await fetch('" + url + "')).blob();const r=new FileReader();r.onload=()=>HyphenApp.saveData(r.result," + jsStr(name) + ");r.readAsDataURL(b);}catch(e){HyphenApp.toast('Could not download this file');}})();";
            web.evaluateJavascript(js, null);
        } else if (url.startsWith("data:")) {
            saveData(url, name);
        } else {
            openOutside(Uri.parse(url));
        }
    }

    private static String jsStr(String s) { return "'" + s.replace("\\", "\\\\").replace("'", "\\'") + "'"; }

    private void saveData(String dataUrl, String name) {
        try {
            int comma = dataUrl.indexOf(',');
            String meta = dataUrl.substring(5, comma);
            String mime = meta.split(";")[0];
            byte[] bytes = meta.contains("base64") ? Base64.decode(dataUrl.substring(comma + 1), Base64.DEFAULT) : Uri.decode(dataUrl.substring(comma + 1)).getBytes("UTF-8");
            if (name == null || name.isEmpty() || name.equals("downloadfile.bin")) {
                String ext = mime.contains("png") ? ".png" : mime.contains("jpeg") ? ".jpg" : mime.contains("pdf") ? ".pdf" : mime.contains("csv") ? ".csv" : "";
                name = "hyphen-suite-" + System.currentTimeMillis() + ext;
            }
            File dir = new File(getCacheDir(), "shared");
            dir.mkdirs();
            File f = new File(dir, name.replaceAll("[^A-Za-z0-9._ -]", "_"));
            try (FileOutputStream o = new FileOutputStream(f)) { o.write(bytes); }
            Uri u = FileProvider.getUriForFile(this, "com.hyphencables.suite.files", f);
            Intent send = new Intent(Intent.ACTION_SEND);
            send.setType(mime.isEmpty() ? "*/*" : mime);
            send.putExtra(Intent.EXTRA_STREAM, u);
            send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            startActivity(Intent.createChooser(send, "Save or share " + f.getName()));
        } catch (Exception e) {
            Toast.makeText(this, "Could not save this file", Toast.LENGTH_SHORT).show();
        }
    }

    private class Bridge {
        @JavascriptInterface
        public void saveData(String dataUrl, String name) { runOnUiThread(() -> MainActivity.this.saveData(dataUrl, name)); }

        @JavascriptInterface
        public void toast(String msg) { runOnUiThread(() -> Toast.makeText(MainActivity.this, msg, Toast.LENGTH_SHORT).show()); }

        @JavascriptInterface
        public void print(String title) {
            runOnUiThread(() -> {
                PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                PrintDocumentAdapter a = web.createPrintDocumentAdapter(title);
                pm.print(title, a, new PrintAttributes.Builder().build());
            });
        }

        @JavascriptInterface
        public void retry() { runOnUiThread(() -> { if (online()) web.loadUrl(HOME); else Toast.makeText(MainActivity.this, "Still offline. Check internet.", Toast.LENGTH_SHORT).show(); }); }

        @JavascriptInterface
        public String version() { return BuildConfigVersion(); }
    }
}
