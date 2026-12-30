package app.daftar.office

import android.app.Activity
import android.app.Application
import android.app.Instrumentation
import android.app.UiAutomation
import android.content.ClipData
import android.content.Context
import android.content.Intent
import android.graphics.Bitmap
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.os.ParcelFileDescriptor
import android.os.Process
import android.os.SystemClock
import android.view.InputDevice
import android.view.InputEvent
import android.view.MotionEvent
import android.view.View
import android.view.ViewGroup
import android.webkit.WebView
import androidx.test.platform.app.InstrumentationRegistry
import java.io.ByteArrayOutputStream
import java.io.File
import java.util.concurrent.CompletableFuture
import java.util.concurrent.TimeUnit
import org.json.JSONArray
import org.json.JSONObject
import org.json.JSONTokener
import org.junit.Assert.assertEquals
import org.junit.rules.TestWatcher
import org.junit.runner.Description

/**
 * A phone with our app on its screen, and a person who uses it. Fingers and keys go through Android and
 * files have the addresses that Android gives them, as in real life.
 *
 * @param isNew whether the app has just been installed, so that it knows nothing of earlier work
 * @param hasRealChooser whether the screens for choosing a file are those of Android. Else none is shown,
 *   and the test says what was chosen.
 * @param hasOwnKeyboard whether the keyboard is the one that the phone came with. Else it is TestKeyboard.
 * @param letters how many times as large as usual they are, as the person has chosen in Android's settings
 */
class Phone(
    private val isNew: Boolean = true,
    private val hasRealChooser: Boolean = false,
    private val hasOwnKeyboard: Boolean = false,
    private val letters: Float = 1f,
) : TestWatcher() {
    private val instrumentation = InstrumentationRegistry.getInstrumentation()
    private val app: Context = instrumentation.targetContext
    // Without this flag Android would think that an app reads the screen to a blind person, and pages would work in another way.
    // Some tests need to read the screens of other apps themselves.
    private val android: UiAutomation =
        instrumentation.getUiAutomation(if (Build.VERSION.SDK_INT >= 31 && !hasRealChooser && !hasOwnKeyboard) UiAutomation.FLAG_DONT_USE_ACCESSIBILITY else 0)
    private var begin = 0L
    /** The app's screen. Android may make it anew at any time. */
    @Volatile lateinit var activity: Activity
        private set
    private val screens = object : Application.ActivityLifecycleCallbacks {
        override fun onActivityCreated(screen: Activity, state: Bundle?) = Unit
        override fun onActivityStarted(screen: Activity) = Unit
        override fun onActivityResumed(screen: Activity) { activity = screen }
        override fun onActivityPaused(screen: Activity) = Unit
        override fun onActivityStopped(screen: Activity) = Unit
        override fun onActivitySaveInstanceState(screen: Activity, state: Bundle) = Unit
        override fun onActivityDestroyed(screen: Activity) = Unit
    }

    override fun starting(test: Description) {
        begin = System.currentTimeMillis()
        val keyboard = if (hasOwnKeyboard) shell("ime list -a -s").lines().first { "inputmethod.latin" in it } else
            "${instrumentation.context.packageName}/${TestKeyboard::class.java.name}"
        for (command in listOf("settings put secure show_ime_with_hard_keyboard 1", "ime enable $keyboard", "ime set $keyboard", "settings put system font_scale $letters")) shell(command)
        until("letters $letters times as large") { app.resources.configuration.fontScale == letters }
        clearTheScreen()
        if (isNew) app.filesDir.listFiles()!!.forEach { it.deleteRecursively() }
        if (!hasRealChooser) instrumentation.addMonitor(chooser)
        val start = app.packageManager.getLaunchIntentForPackage(app.packageName)!!
        (app.applicationContext as Application).registerActivityLifecycleCallbacks(screens)
        activity = instrumentation.startActivitySync(start.addFlags(Intent.FLAG_ACTIVITY_CLEAR_TASK))
        untilHome()
    }

    /** What a test has copied is shown by Android itself, over the first tools of the row, and at times that stays into the next tests. */
    private fun clearTheScreen() {
        if (!isCopyShown()) return
        shell("am broadcast -a android.intent.action.CLOSE_SYSTEM_DIALOGS")
        until("what was copied is no longer shown", 20) { !isCopyShown() }
    }

    private fun isCopyShown() = "ClipboardOverlay" in shell("dumpsys window windows")

    override fun failed(error: Throwable, test: Description) {
        picture("failed ${test.methodName}")
        val focus = shell("dumpsys window").lines().filter { "mCurrentFocus" in it || "mImeShowing" in it }.map { it.trim() }
        tell("${test.methodName}: the page and what has reached it:\n${runCatching { js(STATE) }.getOrElse { it }}\n" +
            "Its faults: ${faults()}\nAndroid: $focus, the page has the focus: ${page?.hasFocus()}, keyboard: $hasKeyboard, " +
            "the second of two taps waits until nothing moves: ${injectNow == null}\n" +
            "Android shows what was copied: ${isCopyShown()}\n" +
            "What Android has done with the screens of the app: ${screensMade()}")
    }

    private fun screensMade() = shell("logcat -d -b events -v brief -s wm_relaunch_activity wm_relaunch_resume_activity wm_destroy_activity wm_create_activity am_proc_died am_kill")
        .lines().filter { app.packageName in it }.takeLast(8)

    /** Writes into the report of the tests. */
    fun tell(text: String) =
        instrumentation.sendStatus(0, Bundle().apply { putString(Instrumentation.REPORT_KEY_STREAMRESULT, "\n$text\n") })

    override fun succeeded(test: Description) = assertEquals("faults that the pages have reported", emptyList<String>(), faults())

    private fun faults(): List<String> {
        val since = "${begin / 1000}.${"${begin % 1000}".padStart(3, '0')}"
        return shell("logcat -d -v raw --pid=${Process.myPid()} -T $since -s Daftar:E").lines()
            .filterNot { it.isBlank() || it.startsWith("-----") || "Failed to load resource" in it }
    }

    override fun finished(test: Description) {
        if (!hasRealChooser) instrumentation.removeMonitor(chooser)
        onMain { activity.finishAndRemoveTask() }
        until("the app is closed") { activity.isDestroyed }
        (app.applicationContext as Application).unregisterActivityLifecycleCallbacks(screens)
    }

    // ---- the page ----

    val page: WebView? get() = onMain { find(activity.window.decorView) }

    private fun find(view: View): WebView? =
        view as? WebView ?: (view as? ViewGroup)?.run { (0 until childCount).firstNotNullOfOrNull { find(getChildAt(it)) } }

    /** The value of an expression in the page. null also when no page is there yet. */
    fun js(expression: String): Any? {
        val answer = CompletableFuture<String>()
        onMain {
            find(activity.window.decorView)?.evaluateJavascript(
                "(() => { try { return [$expression] } catch (error) { return String(error.stack ?? error) } })()", answer::complete,
            ) ?: answer.complete("null")
        }
        return when (val value = JSONTokener(answer.get(60, TimeUnit.SECONDS)).nextValue()) {
            JSONObject.NULL -> null
            is JSONArray -> value.opt(0).takeUnless { it == JSONObject.NULL }
            else -> throw AssertionError("$value\nin $expression")
        }
    }

    /** Runs a script in the page that can wait for something. @return what it returns */
    fun run(script: String): Any? {
        js("""void (window.testAnswer = null, (async () => { $script })().then(
            (value) => { window.testAnswer = { value } }, (error) => { window.testAnswer = { error: error.code + ' ' + (error.stack ?? error) } }))""")
        val answer = until("the end of $script") { js("window.testAnswer") as JSONObject? }
        if (answer.has("error")) throw AssertionError(answer.getString("error"))
        return answer.opt("value").takeUnless { it == JSONObject.NULL }
    }

    /** Waits until it is there, or true. */
    fun <T : Any> until(what: String, seconds: Int = 60, look: () -> T?): T {
        val end = SystemClock.uptimeMillis() + seconds * 1000
        while (true) {
            val found = look()
            if (found != null && found != false) return found
            if (SystemClock.uptimeMillis() > end) throw AssertionError("waited $seconds s for this: $what")
            Thread.sleep(50)
        }
    }

    fun untilHome() = until("the first page") { js("document.querySelector('main')?.ariaBusy === 'false'") }

    /** Waits until the page shows what a finger has done. */
    fun <T : Any> untilDone(what: String, look: () -> T?): T = until(what, 20, look)

    /** Waits until the page has done all that fingers and keys want. What a busy page has not heard of yet comes between the two looks. */
    fun untilQuiet() = untilDone("the page rests") {
        js("performance.now() - window.testLast > 1000") == true && run { Thread.sleep(300); js("performance.now() - window.testLast > 1300") == true }
    }

    /** Waits until a file is open and can be changed. */
    fun untilOpen() {
        until("the file is open") { js("location.pathname.startsWith('/ui/editor/') && document.getElementById('cover')?.hidden === true") }
        js(WATCH)
        Thread.sleep(500)
    }

    // ---- fingers. Places are in the px of the page ----

    fun tap(x: Double, y: Double) = onScreen(x, y).let { (left, top) -> tapScreen(left, top) }

    fun doubleTap(x: Double, y: Double) = onScreen(x, y).let { (left, top) ->
        touch(Step(0, DOWN, left, top), Step(40, UP, left, top), Step(120, DOWN, left, top), Step(160, UP, left, top))
    }

    /** Taps an element that can be seen, as soon as it is there and rests: sheets rise, and the page grows when the keyboard goes. */
    fun tap(selector: String) {
        fun look() = js("""((element) => {
                if (!element) return null;
                const { left, top, width, height } = element.getBoundingClientRect(), x = left + width / 2, y = top + height / 2;
                return element.contains(document.elementFromPoint(x, y)) ? [x, y] : null;
            })(document.querySelector(${JSONObject.quote(selector)}))""") as JSONArray?
        val place = until("$selector, where a finger can reach it") {
            look()?.takeIf { Thread.sleep(250); "$it" == "${look()}" }
        }
        tap(place.getDouble(0), place.getDouble(1))
    }

    /** A finger that stays for a while. */
    fun hold(x: Double, y: Double) = onScreen(x, y).let { (left, top) -> pressScreen(left, top, 800) }

    /** A finger rests on something until that comes with it, and carries it there. */
    fun carry(x: Double, y: Double, toX: Double, toY: Double, stay: Long = 800) = onScreen(x, y).let { (left, top) ->
        val (toLeft, toTop) = onScreen(toX, toY)
        pressScreen(left, top, stay, toLeft - left, toTop - top, rest = 300)
    }

    /** A finger moves to the right and down, or with numbers below 0 to the left and up. */
    fun drag(x: Double, y: Double, across: Double, down: Double = 0.0) = onScreen(x, y).let { (left, top) ->
        val (toLeft, toTop) = onScreen(x + across, y + down)
        pressScreen(left, top, 0, toLeft - left, toTop - top, rest = 100) // so nothing goes on moving afterwards
    }

    /** Places in the px of the screen, also in another app. */
    fun tapScreen(x: Float, y: Float) = touch(Step(0, DOWN, x, y), Step(40, UP, x, y))

    /** A finger goes down, stays for a while, moves and goes up. */
    fun pressScreen(x: Float, y: Float, stay: Long, across: Float = 0f, down: Float = 0f, rest: Long = 0) {
        val moves = if (across == 0f && down == 0f) emptyList() else
            List(10) { Step(stay + 30 * it, MotionEvent.ACTION_MOVE, x + across * (it + 1) / 10, y + down * (it + 1) / 10) }
        touch(Step(0, DOWN, x, y), *moves.toTypedArray(), Step(stay + 30 * moves.size + rest, UP, x + across, y + down))
    }

    private fun onScreen(x: Double, y: Double): Pair<Float, Float> {
        val scale = (js("devicePixelRatio") as Number).toDouble()
        val page = page!!
        val (left, top) = IntArray(2).also { place -> onMain { page.getLocationOnScreen(place) } }
        return (left + x * scale).toFloat() to (top + y * scale).toFloat()
    }

    /** @param at in ms after the first one */
    private class Step(val at: Long, val action: Int, val x: Float, val y: Float)

    /**
     * A finger is as quick as that of a person, however busy the phone is. Android and the app hear of it late then, but
     * know from each event when it was. Returns when the app has heard of all.
     */
    private fun touch(vararg steps: Step) {
        val begin = SystemClock.uptimeMillis()
        var since = begin
        for (step in steps) {
            val time = begin + step.at
            SystemClock.sleep(maxOf(0, time - SystemClock.uptimeMillis()))
            if (step.action == DOWN) since = time
            val finger = MotionEvent.PointerProperties().apply {
                id = 0
                toolType = MotionEvent.TOOL_TYPE_FINGER
            }
            val point = MotionEvent.PointerCoords().apply {
                x = step.x
                y = step.y
                pressure = 1f
                size = 1f
            }
            val event = MotionEvent.obtain(since, time, step.action, 1, arrayOf(finger), arrayOf(point),
                0, 0, 1f, 1f, 0, 0, InputDevice.SOURCE_TOUCHSCREEN, 0)
            val isLast = step === steps.last()
            val isTaken = if (injectNow == null || step === steps.first()) android.injectInputEvent(event, isLast)
                else injectNow.invoke(android, event, isLast, false) as Boolean
            check(isTaken) { "Android has not taken the touch at ${step.x}, ${step.y}" }
            event.recycle()
        }
    }

    // The ordinary way waits until nothing moves on the screen before a finger goes down. A person does so too, but not between
    // two taps: the keyboard is still on its way when the second one comes. This way is for tests only, since Android 12.
    private val injectNow = runCatching {
        UiAutomation::class.java.getMethod("injectInputEvent", InputEvent::class.java, Boolean::class.javaPrimitiveType, Boolean::class.javaPrimitiveType)
    }.getOrNull()

    // ---- the keyboard ----

    val hasKeyboard get() = control("keyboard").getBoolean("shown")
    /** The line that the keyboard finds around the caret, which is the | in it, and whether the next letter should be a capital one. */
    val seenByKeyboard get() = control("keyboard").run {
        "${getString("before")!!.substringAfterLast('\n')}|${getString("after")!!.substringBefore('\n')}" to getBoolean("capital")
    }
    fun untilKeyboard() = untilDone("the keyboard is there") { hasKeyboard }

    /** Does steps of TestKeyboard, for example key("compose", "नम"), key("backspace"). */
    fun type(vararg steps: JSONArray) {
        control("type", JSONArray(steps.asList()).toString())
    }

    /** Types as a keyboard for Hindi does: a word grows letter by letter, and arrives with the space after it. */
    fun write(text: String) = type(*Regex("\\S+\\s*|\\s+").findAll(text).flatMap { part ->
        val word = part.value.trimEnd()
        word.indices.map { end -> key("compose", word.substring(0, end + 1)) } + key("commit", part.value)
    }.toList().toTypedArray())

    // ---- files ----

    /** What the next screens for choosing a file answer. null: the person goes back */
    val choices = ArrayDeque<Uri?>()
    /** The same for the screens where the person may choose several files. */
    val manyChoices = ArrayDeque<List<Uri>>()
    /** The new files that the person has made on such a screen, all with the name that the app proposed. */
    val made = mutableListOf<Uri>()

    /** What the app wanted of another app. That app, or Android's screen for choosing one, is not shown. */
    val sent: MutableList<Intent> = java.util.concurrent.CopyOnWriteArrayList()

    private val chooser = object : Instrumentation.ActivityMonitor() {
        override fun onStartActivity(intent: Intent): Instrumentation.ActivityResult? {
            val isLink = intent.action in listOf(Intent.ACTION_VIEW, Intent.ACTION_SENDTO, Intent.ACTION_DIAL) && intent.data?.scheme != "content" // else pass() opens a file
            if (intent.action == Intent.ACTION_CHOOSER || isLink) {
                sent += intent
                return Instrumentation.ActivityResult(Activity.RESULT_OK, null)
            }
            val isNew = intent.action == Intent.ACTION_CREATE_DOCUMENT
            if (!isNew && intent.action != Intent.ACTION_OPEN_DOCUMENT && intent.action != Intent.ACTION_GET_CONTENT) return null
            if (intent.getBooleanExtra(Intent.EXTRA_ALLOW_MULTIPLE, false)) {
                val files = manyChoices.removeFirst().map(ClipData::Item)
                val clip = files.firstOrNull()?.let { ClipData("", arrayOf("image/*"), it) }
                files.drop(1).forEach { clip!!.addItem(it) }
                return Instrumentation.ActivityResult(if (clip == null) Activity.RESULT_CANCELED else Activity.RESULT_OK, Intent().apply { clipData = clip })
            }
            val choice = if (isNew && choices.isEmpty()) addFile(intent.getStringExtra(Intent.EXTRA_TITLE)!!).also(made::add) else choices.removeFirst()
            return Instrumentation.ActivityResult(if (choice == null) Activity.RESULT_CANCELED else Activity.RESULT_OK, Intent().setData(choice))
        }
    }

    /** @param kind see TestDocuments */
    @Suppress("DEPRECATION")
    fun addFile(name: String, bytes: ByteArray = ByteArray(0), kind: String = "plain"): Uri = control("addFile", name, Bundle().apply {
        putString("kind", kind)
        putByteArray("bytes", bytes)
    }).getParcelable("address")!!

    /** A large file that is on the phone already, where only its owner reaches it. */
    fun addFile(name: String, path: String): Uri = addFile(name).also { file ->
        app.contentResolver.openOutputStream(file, "wt")!!.use { out ->
            ParcelFileDescriptor.AutoCloseInputStream(android.executeShellCommand("cat $path")).use { it.copyTo(out) }
        }
    }

    /** Another app opens a file of its own with ours, or sends it to ours. The way there is the one that Android finds. */
    @Suppress("DEPRECATION")
    fun pass(name: String, bytes: ByteArray, type: String, action: String): Uri {
        val file = control("lend", name, Bundle().apply { putByteArray("bytes", bytes) }).getParcelable<Uri>("address")!!
        val intent = Intent(action).setPackage(app.packageName).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
        if (action == Intent.ACTION_VIEW) intent.setDataAndType(file, type) else intent.setType(type).putExtra(Intent.EXTRA_STREAM, file)
        app.startActivity(intent)
        return file
    }

    fun read(file: Uri): ByteArray = control("readFile", "$file").getByteArray("bytes")!!
    fun remove(file: Uri) = control("removeFile", "$file")
    fun has(file: Uri) = control("hasFile", "$file").getBoolean("has")

    /** A file of tests/fixtures or tests/support. */
    fun sample(name: String): ByteArray = instrumentation.context.assets.open(name).use { it.readBytes() }

    // ---- Android ----

    private fun control(method: String, argument: String? = null, more: Bundle? = null): Bundle =
        app.contentResolver.call(Uri.parse("content://app.daftar.test.control"), method, argument, more)!!

    fun shell(command: String): String =
        ParcelFileDescriptor.AutoCloseInputStream(android.executeShellCommand(command)).use { it.readBytes().decodeToString() }

    fun rotate(rotation: Int) = check(android.setRotation(rotation))

    /** The person goes to the first screen of the phone. */
    fun leaveApp() {
        shell("input keyevent HOME")
        until("the app is in the background") { !activity.hasWindowFocus() }
    }

    /** Opens the app with its icon, as the first screen of the phone does. */
    fun comeBack() {
        shell("am start -a android.intent.action.MAIN -c android.intent.category.LAUNCHER -n ${app.packageName}/${MainActivity::class.java.name}")
        until("the app is on the screen") { activity.hasWindowFocus() }
    }

    /** The backups of unfinished work in the app's own folder. */
    fun drafts() = File(app.filesDir, "store/drafts").walk().filter { it.name == "meta.json" }.toList()

    fun <T> onMain(action: () -> T): T {
        var result: Result<T>? = null
        instrumentation.runOnMainSync { result = runCatching(action) }
        return result!!.getOrThrow()
    }

    /** Keeps a file for someone who looks at it after the tests. */
    fun keep(name: String, bytes: ByteArray) = File(app.getExternalFilesDir("kept"), name).writeBytes(bytes)

    /** Keeps what is on the screen. */
    fun picture(name: String) {
        val screen = android.takeScreenshot() ?: return
        val png = ByteArrayOutputStream().also { screen.compress(Bitmap.CompressFormat.PNG, 100, it) }
        keep("${System.currentTimeMillis() / 1000} $name.png", png.toByteArray())
    }
}

fun key(name: String, vararg more: Any) = JSONArray(listOf(name, *more))

private const val DOWN = MotionEvent.ACTION_DOWN
private const val UP = MotionEvent.ACTION_UP

/** Notes in the page what reaches it: when, what, where, and how late the page takes notice of it. All in ms and px. And what the keyboard does to the field. */
private const val WATCH = """((seen) => {
    window.testSeen = seen;
    window.testLast = 0;
    window.testClicks = 0;
    window.addEventListener('click', () => { window.testClicks++; }, true);
    const note = (event) => {
        const { target, type, pointerType, changedTouches } = event, { clientX, clientY } = changedTouches?.[0] ?? event;
        window.testLast = performance.now();
        seen.push([Math.round(event.timeStamp), type, pointerType, target.id || target.nodeName || 'window ' + innerHeight, Math.round(clientX) || '', Math.round(clientY) || '',
            'late ' + Math.round(performance.now() - event.timeStamp)].join(' '));
    };
    for (const type of ['touchstart', 'touchend', 'touchcancel', 'pointerdown', 'pointercancel', 'click', 'dblclick', 'contextmenu', 'dragstart', 'blur', 'focusin', 'focusout', 'resize'])
        window.addEventListener(type, note, true);
    window.testTyped = [];
    for (const type of ['keydown', 'beforeinput', 'input', 'compositionstart', 'compositionupdate', 'compositionend', 'selectionchange'])
        window.addEventListener(type, (event) => {
            const { selectionStart, selectionEnd, value } = document.activeElement ?? {};
            window.testLast = performance.now();
            window.testTyped.push([Math.round(event.timeStamp), type, event.inputType ?? event.keyCode ?? '', JSON.stringify(event.data ?? ''),
                'field: ' + selectionStart + '-' + selectionEnd + ' of ' + value?.length].join(' '));
        }, true);
})([])"""

private const val STATE = """[
    location.href, document.body.innerText.replace(/\s+/g, ' ').slice(0, 1500),
    'has the focus: ' + document.hasFocus() + ', in it: ' + (document.activeElement?.id || document.activeElement?.nodeName),
    [...document.querySelectorAll('body > *')].map((element) => [element.id || element.nodeName, ...Object.values(element.getBoundingClientRect().toJSON()).slice(0, 4).map(Math.round)].join(' ')).join(', '),
    'window: ' + [innerWidth, innerHeight, devicePixelRatio, visualViewport.scale, Math.round(performance.now())].join(' '),
    ...(window.testSeen ?? []).slice(-60),
    ...(window.testTyped ?? []).slice(-80),
].join('\n')"""
