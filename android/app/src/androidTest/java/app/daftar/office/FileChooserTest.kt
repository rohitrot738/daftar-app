package app.daftar.office

import android.graphics.Rect
import android.os.SystemClock
import android.view.accessibility.AccessibilityNodeInfo
import androidx.test.platform.app.InstrumentationRegistry
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** With Android's own screens for choosing a file, and with the storage of the phone behind them. */
class FileChooserTest {
    @get:Rule val phone = Phone(hasRealChooser = true)
    private val editor = Editor(phone)

    @Test fun aNewFileGoesIntoAFolderOfThePhoneAndOpensFromThere() {
        editor.startNew("word")
        editor.tapText()
        phone.write("फ़ोन में")
        phone.tap("#save")
        press("the button to save") { it.viewIdResourceName == "android:id/button1" }
        phone.until("the file is saved") { phone.js("document.getElementById('file').dataset.status") == "saved" }

        phone.write(" है")
        editor.save() // into the same file, without a question
        phone.tap("#back")
        phone.untilHome()
        phone.tap("#open")
        press("the file") { it.text?.startsWith("नया दस्तावेज़") == true }
        phone.untilOpen()
        assertEquals("फ़ोन में है", editor.text())
        assertTrue(phone.shell("ls /sdcard/Download").contains("नया दस्तावेज़.docx"))
    }

    /** Presses something on Android's screen, which a person would find by its looks. Our app is back afterwards. */
    private fun press(what: String, isIt: (AccessibilityNodeInfo) -> Boolean) {
        val android = InstrumentationRegistry.getInstrumentation().uiAutomation
        fun screen() = android.rootInActiveWindow?.takeUnless { phone.activity.hasWindowFocus() }?.let(::all).orEmpty()
        val pressed = mutableListOf<Rect>()
        var last: Rect? = null
        var again = 0L
        try {
            phone.until("our app after pressing $what") {
                val place = screen().firstOrNull(isIt)?.takeIf { it.isEnabled }?.let { Rect().apply(it::getBoundsInScreen) }
                // The screen can still move away under the finger while the keyboard goes. Then a person presses once more.
                if (place != null && place == last && SystemClock.uptimeMillis() > again) {
                    if (pressed.isEmpty()) phone.picture("before pressing $what")
                    phone.tapScreen(place.exactCenterX(), place.exactCenterY())
                    pressed += place
                    again = SystemClock.uptimeMillis() + 5000
                }
                last = place
                Thread.sleep(300)
                pressed.isNotEmpty() && phone.activity.hasWindowFocus()
            }
        } catch (error: AssertionError) {
            val seen = screen().filter { it.text != null || it.isClickable }.joinToString("\n") {
                "${it.viewIdResourceName} \"${it.text}\" ${Rect().apply(it::getBoundsInScreen).toShortString()} enabled: ${it.isEnabled}"
            }
            throw AssertionError("${error.message}\nPressed at: $pressed\nOn the screen:\n$seen", error)
        }
        if (pressed.size > 1) phone.tell("Pressed $what more than once: $pressed")
    }

    private fun all(node: AccessibilityNodeInfo): List<AccessibilityNodeInfo> =
        listOf(node) + (0 until node.childCount).mapNotNull(node::getChild).flatMap(::all)
}
