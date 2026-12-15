package com.pronospmu.app

import android.annotation.SuppressLint
import android.app.Activity
import android.content.ContentValues
import android.os.Build
import android.os.Bundle
import android.os.Environment
import android.provider.MediaStore
import android.webkit.JavascriptInterface
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.Toast
import org.json.JSONObject
import java.io.File
import java.net.HttpURLConnection
import java.net.URL

class MainActivity : Activity() {

    private lateinit var web: WebView

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        web = WebView(this)
        setContentView(web)
        web.settings.javaScriptEnabled = true
        web.settings.domStorageEnabled = true
        web.settings.allowFileAccess = true
        web.webViewClient = WebViewClient()
        web.addJavascriptInterface(Bridge(), "Android")
        if (savedInstanceState == null) {
            web.loadUrl("file:///android_asset/index.html")
        } else {
            web.restoreState(savedInstanceState)
        }
    }

    override fun onSaveInstanceState(outState: Bundle) {
        super.onSaveInstanceState(outState)
        web.saveState(outState)
    }

    @Deprecated("Deprecated in Java")
    override fun onBackPressed() {
        if (web.canGoBack()) web.goBack() else super.onBackPressed()
    }

    /** Pont JavaScript <-> Android : requetes HTTP natives (pas de blocage CORS) et export CSV. */
    inner class Bridge {

        @JavascriptInterface
        fun get(id: Int, url: String) {
            Thread {
                var ok = true
                val body: String = try {
                    if (!url.startsWith("https://")) throw IllegalArgumentException("URL https requise")
                    val c = URL(url).openConnection() as HttpURLConnection
                    c.connectTimeout = 15000
                    c.readTimeout = 20000
                    c.setRequestProperty("Accept", "application/json")
                    c.setRequestProperty("User-Agent", "Mozilla/5.0 (Linux; Android) PronosPMU/1.0")
                    val code = c.responseCode
                    if (code in 200..299) {
                        c.inputStream.bufferedReader(Charsets.UTF_8).use { it.readText() }
                    } else {
                        ok = false
                        "HTTP $code"
                    }
                } catch (e: Exception) {
                    ok = false
                    e.message ?: "Erreur reseau"
                }
                runOnUiThread {
                    web.evaluateJavascript("window.__nativeResp($id,$ok,${JSONObject.quote(body)})", null)
                }
            }.start()
        }

        @JavascriptInterface
        fun saveCsv(name: String, text: String) {
            try {
                if (Build.VERSION.SDK_INT >= 29) {
                    val v = ContentValues().apply {
                        put(MediaStore.Downloads.DISPLAY_NAME, name)
                        put(MediaStore.Downloads.MIME_TYPE, "text/csv")
                        put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS)
                    }
                    val uri = contentResolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v)
                        ?: throw IllegalStateException("Creation du fichier impossible")
                    contentResolver.openOutputStream(uri)!!.use { it.write(text.toByteArray(Charsets.UTF_8)) }
                    toast("Enregistre dans Telechargements : $name")
                } else {
                    val dir = getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS)
                    val f = File(dir, name)
                    f.writeText(text, Charsets.UTF_8)
                    toast("Enregistre : ${f.absolutePath}")
                }
            } catch (e: Exception) {
                toast("Echec de l'export : ${e.message}")
            }
        }

        private fun toast(m: String) {
            runOnUiThread { Toast.makeText(this@MainActivity, m, Toast.LENGTH_LONG).show() }
        }
    }
}
