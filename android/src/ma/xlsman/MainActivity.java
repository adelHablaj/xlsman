package ma.xlsman;

import android.Manifest;
import android.app.Activity;
import android.app.AlertDialog;
import android.content.ContentValues;
import android.content.Intent;
import android.content.pm.ApplicationInfo;
import android.content.pm.PackageManager;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.util.Log;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** Affiche l'outil (index.html, copié dans l'APK), choisit les fichiers et enregistre les résultats. */
public class MainActivity extends Activity {
  private static final String PAGE = "file:///android_asset/index.html";
  private static final int CHOIX = 1;
  private static final int CHROMIUM_MIN = 85;   // syntaxe JavaScript utilisée par l'outil

  private WebView vue;
  private ValueCallback<Uri[]> enAttente;

  @Override protected void onCreate(Bundle etat) {
    super.onCreate(etat);
    if ((getApplicationInfo().flags & ApplicationInfo.FLAG_DEBUGGABLE) != 0) WebView.setWebContentsDebuggingEnabled(true);
    vue = new WebView(this);
    setContentView(vue);
    WebSettings s = vue.getSettings();
    s.setJavaScriptEnabled(true);
    s.setDomStorageEnabled(true);
    s.setAllowFileAccess(false);   // les fichiers inclus dans l'APK restent lisibles
    vue.setWebViewClient(new WebViewClient() {
      @Override public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
        return !r.getUrl().toString().startsWith("file:///android_asset/");
      }
    });
    vue.setWebChromeClient(new WebChromeClient() {
      @Override public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> rappel, FileChooserParams p) {
        if (enAttente != null) enAttente.onReceiveValue(null);
        enAttente = rappel;
        // Tous les types : beaucoup d'applications déclarent mal les fichiers Excel, qui seraient grisés
        Intent i = new Intent(Intent.ACTION_GET_CONTENT).addCategory(Intent.CATEGORY_OPENABLE).setType("*/*")
            .putExtra(Intent.EXTRA_ALLOW_MULTIPLE, p.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE);
        try {
          startActivityForResult(i, CHOIX);
        } catch (RuntimeException e) {
          enAttente = null;
          message("تعذّر فتح مستعرض الملفات");
          return false;
        }
        return true;
      }
    });
    vue.addJavascriptInterface(new Pont(), "PontAndroid");
    vue.loadUrl(PAGE);

    Matcher m = Pattern.compile("Chrome/(\\d+)").matcher(s.getUserAgentString());
    if (m.find() && Integer.parseInt(m.group(1)) < CHROMIUM_MIN) {
      message("يجب تحديث «Android System WebView» من متجر Play لكي تعمل الأداة");
    }
    if (Build.VERSION.SDK_INT < 29
        && checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE) != PackageManager.PERMISSION_GRANTED) {
      requestPermissions(new String[] { Manifest.permission.WRITE_EXTERNAL_STORAGE }, 0);
    }
  }

  @Override protected void onActivityResult(int demande, int resultat, Intent donnees) {
    if (demande != CHOIX || enAttente == null) return;
    Uri[] uris = null;
    if (resultat == RESULT_OK && donnees != null) {
      if (donnees.getClipData() != null) {
        uris = new Uri[donnees.getClipData().getItemCount()];
        for (int i = 0; i < uris.length; i++) uris[i] = donnees.getClipData().getItemAt(i).getUri();
      } else if (donnees.getData() != null) {
        uris = new Uri[] { donnees.getData() };
      }
    }
    enAttente.onReceiveValue(uris);
    enAttente = null;
  }

  /** Retour : garder le travail en cours au lieu de fermer l'outil. */
  @Override public void onBackPressed() { moveTaskToBack(true); }

  @Override protected void onDestroy() {
    vue.destroy();
    super.onDestroy();
  }

  private void message(String texte) {
    new AlertDialog.Builder(this).setMessage(texte).setPositiveButton("حسناً", null).show();
  }

  private void proposer(String nom, Uri uri, String type) {
    if (isFinishing()) return;
    AlertDialog.Builder b = new AlertDialog.Builder(this)
        .setTitle("حُفظ في مجلد التنزيلات").setMessage(nom).setNegativeButton("إغلاق", null);
    if (uri != null) {
      Intent ouvrir = new Intent(Intent.ACTION_VIEW).setDataAndType(uri, type).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
      Intent partager = new Intent(Intent.ACTION_SEND).setType(type).putExtra(Intent.EXTRA_STREAM, uri)
          .addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
      b.setPositiveButton("فتح", (d, w) -> lancer(ouvrir));
      b.setNeutralButton("مشاركة", (d, w) -> lancer(Intent.createChooser(partager, nom)));
    }
    b.show();
  }

  private void lancer(Intent i) {
    try { startActivity(i); } catch (RuntimeException e) { message("لا يوجد تطبيق لفتح هذا الملف — الملف محفوظ في مجلد التنزيلات"); }
  }

  /** Appelé par telecharger() dans app.js : reçoit un fichier morceau par morceau. */
  private class Pont {
    private OutputStream flux;
    private Uri uri;
    private File fichier;
    private String nom, type;

    @JavascriptInterface public synchronized boolean commencer(String nomVoulu, String typeMime) {
      abandonner();
      nom  = nomVoulu.replaceAll("[\\\\/:*?\"<>|\\p{Cntrl}]", "_");
      type = typeMime;
      try {
        if (Build.VERSION.SDK_INT >= 29) {
          ContentValues v = new ContentValues();
          v.put(MediaStore.Downloads.DISPLAY_NAME, nom);
          v.put(MediaStore.Downloads.MIME_TYPE, type);
          v.put(MediaStore.Downloads.IS_PENDING, 1);
          uri  = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
          flux = getContentResolver().openOutputStream(uri);
        } else {
          File dossier = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
          dossier.mkdirs();
          int point = nom.lastIndexOf('.');
          fichier = new File(dossier, nom);
          for (int n = 1; fichier.exists(); n++) {
            fichier = new File(dossier, nom.substring(0, point) + " (" + n + ")" + nom.substring(point));
          }
          nom  = fichier.getName();
          flux = new FileOutputStream(fichier);
        }
        return flux != null;
      } catch (IOException | RuntimeException e) {
        return echec(e);
      }
    }

    @JavascriptInterface public synchronized boolean ecrire(String base64) {
      try {
        flux.write(Base64.decode(base64, Base64.DEFAULT));
        return true;
      } catch (IOException | RuntimeException e) {
        return echec(e);
      }
    }

    @JavascriptInterface public synchronized boolean terminer() {
      try {
        flux.close();
        flux = null;
        if (uri != null) {
          ContentValues v = new ContentValues();
          v.put(MediaStore.Downloads.IS_PENDING, 0);
          getContentResolver().update(uri, v, null, null);
        }
        final Uri fini = uri;
        final String n = nom, t = type;
        uri = null;
        fichier = null;
        runOnUiThread(() -> proposer(n, fini, t));
        return true;
      } catch (IOException | RuntimeException e) {
        return echec(e);
      }
    }

    private boolean echec(Exception e) {
      Log.e("Xlsman", "Enregistrement impossible", e);
      abandonner();
      return false;
    }

    /** Ne jamais laisser un fichier incomplet. */
    private void abandonner() {
      try { if (flux != null) flux.close(); } catch (IOException e) { Log.w("Xlsman", e); }
      try { if (uri != null) getContentResolver().delete(uri, null, null); } catch (RuntimeException e) { Log.w("Xlsman", e); }
      if (fichier != null) fichier.delete();
      flux = null;
      uri = null;
      fichier = null;
    }
  }
}
