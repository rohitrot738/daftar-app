package app.daftar.office

import android.app.Activity
import android.app.AlertDialog
import android.content.ActivityNotFoundException
import android.content.Intent
import android.content.MutableContextWrapper
import android.content.pm.ActivityInfo
import android.graphics.Color
import android.graphics.Insets
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.util.Log
import android.view.View
import android.view.WindowInsets
import android.view.WindowInsets.Type
import android.view.WindowInsetsController
import android.view.WindowManager
import android.webkit.ConsoleMessage
import android.webkit.RenderProcessGoneDetail
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.LinearLayout
import android.widget.LinearLayout.LayoutParams
import android.widget.LinearLayout.LayoutParams.MATCH_PARENT

/** The only screen of the app. It holds the pages of web/ and keeps them between the bars of the phone and above the keyboard. */
class MainActivity : Activity() {
    private lateinit var documents: Documents
    private lateinit var store: PrivateStore
    private lateinit var frame: LinearLayout
    private lateinit var head: View // behind the bar with the clock, in the colour of the page's own head
    private var headColour = 0
    private var whole: String? = null // how a slide show has the whole screen: "landscape" or "portrait"

    private var page: WebView? = null
    private var bridge: Bridge? = null
    private var isShown = false
    private var isFileOpen = false
    private var chosen: ((Result<List<Uri>>) -> Unit)? = null
    private var received: Uri? = null // from another app, and not yet asked for by a page

    /** What goes on when Android makes the screen anew. It does so for what no app can take itself, such as new colours after the wallpaper has changed. */
    private class Kept(
        val page: WebView, val bridge: Bridge, val documents: Documents, val store: PrivateStore, val isFileOpen: Boolean, val headColour: Int,
        val whole: String?, val chosen: ((Result<List<Uri>>) -> Unit)?, val received: Uri?,
    )

    override fun onCreate(state: Bundle?) {
        super.onCreate(state)
        // Some ways to open the app that is already open put a second one on top of it.
        if (!isTaskRoot && intent.hasCategory(Intent.CATEGORY_LAUNCHER)) return finish()

        // Android starts the app anew after closing it, or from the list of recent apps, with the file of long ago.
        if (state == null && intent.flags and Intent.FLAG_ACTIVITY_LAUNCHED_FROM_HISTORY == 0) received = fileIn(intent)

        @Suppress("DEPRECATION") // what is there instead of it is not a part of Android itself
        val kept = lastNonConfigurationInstance as Kept?
        documents = kept?.documents ?: Documents(applicationContext)
        store = kept?.store ?: PrivateStore(filesDir)
        head = View(this)
        frame = LinearLayout(this).apply {
            orientation = LinearLayout.VERTICAL
            addView(head, MATCH_PARENT, 0)
            setOnApplyWindowInsetsListener { _, insets -> makeRoom(insets) }
        }
        setContentView(frame)
        headColour = getColor(R.color.desk)
        dress()
        if (kept != null) goOnWith(kept) else if (chromeVersion() < OLDEST) askForUpdate() else showHome()
    }

    private fun goOnWith(kept: Kept) {
        isFileOpen = kept.isFileOpen
        headColour = kept.headColour
        chosen = kept.chosen
        received = kept.received
        (kept.page.context as MutableContextWrapper).baseContext = this
        kept.bridge.activity = this
        show(kept.page, kept.bridge)
        if (kept.whole != null) fullScreen(kept.whole) else dress()
    }

    @Deprecated("What is there instead of it is not a part of Android itself")
    override fun onRetainNonConfigurationInstance(): Any? {
        val kept = Kept(page ?: return null, bridge ?: return null, documents, store, isFileOpen, headColour, whole, chosen, synchronized(this) { received })
        frame.removeView(page)
        page = null
        bridge = null
        return kept
    }

    // ---- the page ----

    private fun showHome() {
        val view = WebView(MutableContextWrapper(this))
        @Suppress("SetJavaScriptEnabled")
        view.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true // the engine asks for it
            allowFileAccess = false
            allowContentAccess = false
            blockNetworkLoads = true // only Updates.kt goes to the internet. No page does, nor anything in a file that is open
            mediaPlaybackRequiresUserGesture = false // a slide may let a video begin by itself
        }
        view.importantForAutofill = View.IMPORTANT_FOR_AUTOFILL_NO_EXCLUDE_DESCENDANTS
        show(view, Bridge(this, view, documents, store).also { view.addJavascriptInterface(it, "DaftarAndroid") })
        view.loadUrl(AppServer.ORIGIN + if (isFileOpen) "/index.html?fault=1" else "/index.html") // it says what became of the file
    }

    private fun show(view: WebView, itsBridge: Bridge) {
        view.webViewClient = Client(AppServer(assets, documents, store))
        view.webChromeClient = object : WebChromeClient() {
            override fun onConsoleMessage(message: ConsoleMessage): Boolean {
                Log.println(if (message.messageLevel() == ConsoleMessage.MessageLevel.ERROR) Log.ERROR else Log.INFO, "Daftar", "${message.message()} (${message.sourceId()}:${message.lineNumber()})")
                return true
            }
        }
        frame.addView(view, LayoutParams(MATCH_PARENT, 0, 1f))
        page = view
        bridge = itsBridge
    }

    private fun removePage() {
        frame.removeView(page)
        page?.destroy()
        page = null
        bridge?.close()
        bridge = null
        chosen = null // nobody waits for a file any more
    }

    private inner class Client(private val server: AppServer) : WebViewClient() {
        override fun shouldInterceptRequest(view: WebView, request: WebResourceRequest) = server.answer(request.url)

        override fun shouldOverrideUrlLoading(view: WebView, request: WebResourceRequest) =
            !request.url.toString().startsWith("${AppServer.ORIGIN}/") // nothing leads out of the app

        override fun onPageCommitVisible(view: WebView, url: String) {
            isFileOpen = "/editor/" in url
            view.evaluateJavascript("getComputedStyle(document.querySelector('header')).backgroundColor") { colour ->
                val parts = Regex("\\d+").findAll(colour).map { it.value.toInt() }.toList()
                if (parts.size >= 3) headColour = Color.rgb(parts[0], parts[1], parts[2])
                dress()
            }
        }

        /** The part of Android that runs the page has crashed, or was closed to make room. The last backup is on the first page. */
        override fun onRenderProcessGone(view: WebView, detail: RenderProcessGoneDetail): Boolean {
            Log.w("Daftar", "the page is gone, crashed: ${detail.didCrash()}")
            fullScreen(null)
            removePage()
            if (isShown) showHome()
            return true
        }
    }

    override fun onStart() {
        super.onStart()
        isShown = true
        if (page == null && chromeVersion() >= OLDEST) showHome()
    }

    override fun onPause() {
        super.onPause()
        page?.evaluateJavascript("window.daftarPause?.()", null)
    }

    override fun onStop() {
        super.onStop()
        isShown = false
    }

    override fun onDestroy() {
        super.onDestroy()
        if (::frame.isInitialized) removePage()
    }

    @Deprecated("Android 13 has another way, which does not exist before it")
    override fun onBackPressed() {
        val page = page ?: return super.onBackPressed()
        page.evaluateJavascript("window.daftarBack?.()") { if (it != "true") super.onBackPressed() }
    }

    // ---- other apps' screens ----

    /** Lets the user choose files there. then: gets their addresses, none when the user went back */
    fun choose(screen: Intent, then: (Result<List<Uri>>) -> Unit) = runOnUiThread {
        if (chosen != null) return@runOnUiThread then(Result.success(emptyList())) // one is open already
        chosen = then
        try {
            startActivityForResult(screen, if (screen.action == Intent.ACTION_CREATE_DOCUMENT) NEW_FILE else 0)
        } catch (error: ActivityNotFoundException) {
            chosen = null
            then(Result.failure(error))
        }
    }

    override fun onActivityResult(request: Int, result: Int, data: Intent?) {
        val files = if (result == RESULT_OK && data != null) filesIn(data) else emptyList()
        val then = chosen
        chosen = null
        if (then != null) then(Result.success(files))
        else if (request == NEW_FILE) files.forEach { Thread { documents.giveUp(it) }.start() } // Android had closed the page meanwhile
    }

    /** One file is the data of the answer. Several are its clip, and some apps give the first of them as the data, too. */
    private fun filesIn(answer: Intent): List<Uri> {
        val clip = answer.clipData
        val more = List(clip?.itemCount ?: 0) { clip!!.getItemAt(it).uri }
        return (listOf(answer.data) + more).filterNotNull().distinct()
    }

    // ---- files from other apps ----

    override fun onNewIntent(intent: Intent) {
        super.onNewIntent(intent)
        val file = fileIn(intent) ?: return // the person came back with the icon of the app
        synchronized(this) { received = file }
        page?.evaluateJavascript("window.daftarReceived?.()", null)
    }

    /** The file that another app has opened with ours, or sent to it. */
    @Suppress("DEPRECATION")
    private fun fileIn(intent: Intent): Uri? = when (intent.action) {
        Intent.ACTION_VIEW -> intent.data
        Intent.ACTION_SEND -> intent.getParcelableExtra(Intent.EXTRA_STREAM)
        else -> null
    }?.takeIf { it.scheme == "content" && it.host != "$packageName.outgoing" } // what the app itself can read must come from the person

    /** @return each file once */
    @Synchronized
    fun takeReceived(): Uri? = received.also { received = null }

    // ---- the screen ----

    /** The page has the whole screen, held "landscape" or "portrait", and the screen stays on. null: as before */
    fun fullScreen(way: String?) {
        whole = way
        requestedOrientation = when (way) {
            "landscape" -> ActivityInfo.SCREEN_ORIENTATION_SENSOR_LANDSCAPE
            "portrait" -> ActivityInfo.SCREEN_ORIENTATION_SENSOR_PORTRAIT
            else -> ActivityInfo.SCREEN_ORIENTATION_UNSPECIFIED
        }
        if (way != null) window.addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON)
        else window.clearFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON)
        dress()
    }

    /** The page lies between the bars and above the keyboard, and hears nothing of them, for else it would make room too. */
    @Suppress("DEPRECATION")
    private fun makeRoom(insets: WindowInsets): WindowInsets {
        if (Build.VERSION.SDK_INT < 30) {
            setRoom(insets.systemWindowInsetLeft, insets.systemWindowInsetTop, insets.systemWindowInsetRight, insets.systemWindowInsetBottom)
            return insets.consumeSystemWindowInsets()
        }
        val inTheWay = Type.systemBars() or Type.displayCutout() or Type.ime()
        insets.getInsets(inTheWay).run { setRoom(left, top, right, bottom) }
        return WindowInsets.Builder(insets).setInsets(inTheWay, Insets.NONE).build()
    }

    private fun setRoom(left: Int, top: Int, right: Int, bottom: Int) {
        head.layoutParams = head.layoutParams.apply { height = top }
        frame.setPadding(left, 0, right, bottom)
    }

    /** The bars of the phone take the colours of the page, and are away while it has the whole screen. */
    @Suppress("DEPRECATION")
    private fun dress() {
        val colour = if (whole != null) Color.BLACK else headColour
        head.setBackgroundColor(colour)
        frame.setBackgroundColor(if (whole != null) Color.BLACK else Color.WHITE)
        window.statusBarColor = Color.TRANSPARENT
        window.navigationBarColor = Color.TRANSPARENT
        if (Build.VERSION.SDK_INT >= 29) window.isNavigationBarContrastEnforced = false
        val hasDarkSigns = Color.luminance(colour) > 0.18f // from there on black stands out more than white

        if (Build.VERSION.SDK_INT >= 30) {
            window.setDecorFitsSystemWindows(false)
            val bars = window.insetsController ?: return
            val dark = WindowInsetsController.APPEARANCE_LIGHT_STATUS_BARS
            val darkBelow = WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS
            bars.setSystemBarsAppearance((if (hasDarkSigns) dark else 0) or darkBelow, dark or darkBelow)
            bars.systemBarsBehavior = WindowInsetsController.BEHAVIOR_SHOW_TRANSIENT_BARS_BY_SWIPE
            if (whole != null) bars.hide(Type.systemBars()) else bars.show(Type.systemBars())
        } else {
            window.decorView.systemUiVisibility = View.SYSTEM_UI_FLAG_LAYOUT_STABLE or
                View.SYSTEM_UI_FLAG_LAYOUT_FULLSCREEN or View.SYSTEM_UI_FLAG_LAYOUT_HIDE_NAVIGATION or
                View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR or (if (hasDarkSigns) View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR else 0) or
                if (whole != null) View.SYSTEM_UI_FLAG_FULLSCREEN or View.SYSTEM_UI_FLAG_HIDE_NAVIGATION or View.SYSTEM_UI_FLAG_IMMERSIVE_STICKY else 0
        }
    }

    // ---- the part of Android that shows pages ----

    private fun chromeVersion(): Int = try {
        Regex("Chrome/(\\d+)").find(WebSettings.getDefaultUserAgent(this))!!.groupValues[1].toInt()
    } catch (_: RuntimeException) { // it is missing, or being updated right now
        0
    }

    private fun askForUpdate() {
        val part = WebView.getCurrentWebViewPackage()?.packageName ?: "com.google.android.webview"
        AlertDialog.Builder(this).setTitle(R.string.old_title).setMessage(R.string.old_text)
            .setPositiveButton(R.string.old_update) { _, _ ->
                try {
                    startActivity(Intent(Intent.ACTION_VIEW, Uri.parse("https://play.google.com/store/apps/details?id=$part")))
                } catch (_: ActivityNotFoundException) { // neither a store nor a browser on this phone
                }
            }
            .setOnDismissListener { finish() }
            .show()
    }

    private companion object {
        const val OLDEST = 103 // Chrome version. The browser tests pass on it.
        const val NEW_FILE = 1
    }
}
