package app.daftar.office

import android.content.ClipData
import android.content.ClipboardManager
import android.content.Intent
import android.net.Uri
import android.os.Build
import android.util.Base64
import android.util.Log
import android.webkit.JavascriptInterface
import android.webkit.WebView
import java.util.concurrent.Executor
import java.util.concurrent.Executors
import org.json.JSONArray
import org.json.JSONObject

/** What a page can ask the phone for: window.DaftarAndroid. The other half is web/js/platform-android.js. */
class Bridge(@Volatile var activity: MainActivity, private val page: WebView, private val documents: Documents, private val store: PrivateStore) {
    private val worker = Executors.newSingleThreadExecutor() // one thing after the other, in the order of the questions
    private val updates = Updates(activity.applicationContext)
    private val line = Executors.newSingleThreadExecutor() // to the internet: a slow one must not keep anything else waiting
    private val clipboard = activity.applicationContext.getSystemService(ClipboardManager::class.java)!!

    @JavascriptInterface
    fun uploadBegin(): String = store.begin()

    @JavascriptInterface
    fun uploadChunk(upload: String, base64: String): Boolean = store.add(upload, Base64.decode(base64, Base64.DEFAULT))

    @JavascriptInterface
    fun call(id: Int, method: String, args: String) {
        val given = JSONObject(args)
        when (method) {
            "pickFile" -> choose(id, filesOf(given.getString("kind"))) { files -> files.firstOrNull()?.let(::take) }
            "pickFiles" -> choose(id, filesOf(given.getString("kind")).putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true)) { files -> JSONArray(files.map(::take)) }
            "createFile" -> choose(id, newFile(given.getString("name"), given.getString("mime"))) { files -> files.firstOrNull()?.also(documents::expectContent)?.let(::take) }
            "findUpdate" -> answer(id, line) { updates.find() }
            "loadUpdate" -> answer(id, line) { updates.load { percent -> tell("window.daftarLoaded?.($percent)") } }
            "installUpdate" -> updates.install { outcome -> if (!worker.isShutdown) answer(id) { outcome.getOrThrow() } }
            else -> answer(id) { answerTo(method, given) }
        }
    }

    fun close() {
        worker.shutdown()
        line.shutdown()
        updates.drop()
    }

    private fun answerTo(method: String, given: JSONObject): Any? = when (method) {
        "describeFile" -> documents.describe(given.getString("id"))
        "writeFile" -> store.use(given.getString("upload")) { documents.write(given.getString("id"), it) }
        "sendFile" -> store.use(given.getString("upload")) { Outgoing.send(activity, given.getString("name"), given.getString("mime"), it) }
        "printPdf" -> store.use(given.getString("upload")) { Printing.print(activity, given.getString("name"), it) }
        "openLink" -> openLink(Uri.parse(given.getString("address")).normalizeScheme())
        "received" -> activity.takeReceived()?.let {
            documents.keepAccess(it)
            documents.describe("$it") ?: throw Fault("gone")
        }
        "writeStore" -> store.write(given.getString("path"), given.getString("upload"))
        "listStore" -> JSONArray(store.list(given.getString("path")).map {
            JSONObject().put("path", it.path).put("size", it.size).put("modified", it.modified)
        })
        "removeStore" -> store.remove(given.getString("path"))
        "dropUpdate" -> updates.drop()
        "fullScreen" -> activity.runOnUiThread { activity.fullScreen(if (given.isNull("way")) null else given.getString("way")) }
        "copy" -> copy(given.getString("text"), given.getString("html"))
        "paste" -> paste()
        else -> throw IllegalArgumentException(method)
    }

    private fun answer(id: Int, on: Executor = worker, action: () -> Any?) = on.execute {
        val (isDone, value) = try {
            true to action().takeUnless { it == Unit }
        } catch (error: Throwable) { // also too little memory
            Log.w("Daftar", error)
            false to JSONObject().put("code", codeOf(error)).put("message", error.toString())
        }
        val answer = JSONArray(listOf(id, isDone, value))
        tell("window.daftarAnswer?.(...$answer)")
    }

    private fun tell(what: String) = activity.runOnUiThread { page.evaluateJavascript(what, null) }

    // ---- files ----

    private fun choose(id: Int, screen: Intent, use: (List<Uri>) -> Any?) = activity.choose(screen) { chosen -> answer(id) { use(chosen.getOrThrow()) } }

    private fun take(file: Uri): JSONObject {
        documents.keepAccess(file)
        return documents.describe("$file") ?: throw Fault("gone")
    }

    private fun filesOf(kind: String) = when (kind) {
        "image" -> anyOf("image/*")
        "video" -> anyOf("video/*")
        "sound" -> anyOf("audio/*")
        "pdf" -> anyOf("application/pdf")
        else -> officeFiles()
    }

    private fun officeFiles() = Intent(Intent.ACTION_OPEN_DOCUMENT).addCategory(Intent.CATEGORY_OPENABLE).setType("*/*").putExtra(
        Intent.EXTRA_MIME_TYPES, officeTypes.flatMap { listOf(it, it.lowercase()) }.distinct().toTypedArray(),
    )

    // With a capital letter or without, as in the manifest. Some apps know no better type for such a file than "bytes" or "zip".
    private val officeTypes = listOf(
        "$NEW.wordprocessingml.document", "$NEW.wordprocessingml.template", "application/msword", "$WORD.document.macroEnabled.12", "$WORD.template.macroEnabled.12",
        "$NEW.spreadsheetml.sheet", "$NEW.spreadsheetml.template", EXCEL, "$EXCEL.sheet.macroEnabled.12", "$EXCEL.template.macroEnabled.12", "$EXCEL.sheet.binary.macroEnabled.12",
        "$NEW.presentationml.presentation", "$NEW.presentationml.slideshow", "$NEW.presentationml.template", POWERPOINT,
        "$POWERPOINT.presentation.macroEnabled.12", "$POWERPOINT.slideshow.macroEnabled.12", "$POWERPOINT.template.macroEnabled.12",
        "$OPEN.text", "$OPEN.text-flat-xml", "$OPEN.spreadsheet", "$OPEN.spreadsheet-flat-xml", "$OPEN.presentation",
        "application/pdf", "application/rtf", "application/xml", "text/*", "application/octet-stream", "application/zip",
    )

    private fun anyOf(type: String) = Intent(Intent.ACTION_GET_CONTENT).addCategory(Intent.CATEGORY_OPENABLE).setType(type)

    private fun newFile(name: String, type: String) =
        Intent(Intent.ACTION_CREATE_DOCUMENT).addCategory(Intent.CATEGORY_OPENABLE).setType(type).putExtra(Intent.EXTRA_TITLE, name)

    // ---- links ----

    /** Another app shows it: the pages of this one have no way to the internet. A number is only dialled, the call begins with the person's own tap. */
    private fun openLink(address: Uri) {
        val action = when (address.scheme) {
            "http", "https" -> Intent.ACTION_VIEW
            "mailto" -> Intent.ACTION_SENDTO
            "tel" -> Intent.ACTION_DIAL
            else -> throw IllegalArgumentException("$address")
        }
        activity.startActivity(Intent(action, address))
    }

    // ---- clipboard ----

    private fun copy(text: String, html: String): Boolean {
        clipboard.setPrimaryClip(ClipData.newHtmlText(activity.getString(R.string.app_name), text, html))
        return Build.VERSION.SDK_INT >= 33 // from there on Android itself shows what was copied
    }

    private fun paste(): JSONObject {
        val item = clipboard.primaryClip?.takeIf { it.itemCount > 0 }?.getItemAt(0)
        return JSONObject().put("text", item?.text?.toString() ?: "").put("html", item?.htmlText ?: "")
    }

    private companion object {
        const val NEW = "application/vnd.openxmlformats-officedocument"
        const val OPEN = "application/vnd.oasis.opendocument"
        const val WORD = "application/vnd.ms-word"
        const val EXCEL = "application/vnd.ms-excel"
        const val POWERPOINT = "application/vnd.ms-powerpoint"
    }
}
