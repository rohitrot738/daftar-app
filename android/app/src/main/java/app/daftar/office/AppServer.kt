package app.daftar.office

import android.content.res.AssetManager
import android.net.Uri
import android.webkit.WebResourceResponse
import java.io.InputStream

/**
 * Answers every request of the pages: from the app itself, from the user's files and from the app's
 * own store. Nothing is ever asked from the network, which is closed to the pages, see MainActivity.
 */
class AppServer(private val assets: AssetManager, private val documents: Documents, private val store: PrivateStore) {
    /** Runs on several threads at once. @return null when the page has the content itself (data:) */
    fun answer(url: Uri): WebResourceResponse? {
        if (url.scheme == "data") return null
        if ("${url.scheme}://${url.authority}" != ORIGIN) return answer(403, "elsewhere".byteInputStream())
        return try {
            when (val path = url.path!!) {
                "/bridge/document" -> answer(200, documents.open(url.getQueryParameter("id")!!))
                "/bridge/store" -> store.find(url.getQueryParameter("path")!!)?.let { answer(200, it.inputStream()) } ?: answer(204, "".byteInputStream())
                "/" -> answer(200, assets.open("index.html"), TYPES["html"])
                else -> answer(200, assets.open(path.removePrefix("/")), TYPES[path.substringAfterLast('.', "")])
            }
        } catch (error: Exception) {
            answer(404, codeOf(error).byteInputStream())
        }
    }

    private fun answer(status: Int, content: InputStream, type: String? = null) = WebResourceResponse(
        type ?: "application/octet-stream", if (type?.startsWith("text/") == true) "utf-8" else null,
        status, if (status < 300) "OK" else "Refused", mapOf("Cache-Control" to "no-store"), content,
    )

    companion object {
        const val ORIGIN = "https://appassets.androidplatform.net" // Google keeps this name for pages inside apps
        val TYPES = mapOf(
            "html" to "text/html", "js" to "text/javascript", "css" to "text/css", "txt" to "text/plain", "json" to "application/json",
            "svg" to "image/svg+xml", "png" to "image/png", "webp" to "image/webp", "cur" to "image/x-icon", "woff" to "font/woff", "wasm" to "application/wasm",
        )
    }
}
