package app.daftar.office

import android.accessibilityservice.AccessibilityServiceInfo
import android.graphics.Rect
import android.view.accessibility.AccessibilityNodeInfo
import android.view.accessibility.AccessibilityWindowInfo
import androidx.test.platform.app.InstrumentationRegistry
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Rule
import org.junit.Test

/** With the keyboard that the phone came with, whose keys a finger presses. It corrects, completes and capitalises words. */
class OwnKeyboardTest {
    @get:Rule val phone = Phone(hasOwnKeyboard = true)
    private val editor = Editor(phone)
    private val android = InstrumentationRegistry.getInstrumentation().uiAutomation

    @Before fun openADocument() {
        android.serviceInfo = android.serviceInfo.apply { flags = flags or AccessibilityServiceInfo.FLAG_RETRIEVE_INTERACTIVE_WINDOWS }
        editor.startNew("word")
        editor.touchText()
        phone.until("the keyboard") { keys().isNotEmpty() }
        Thread.sleep(1000)
    }

    @Test fun wordsAndBackspace() {
        type("hello world")
        assertEquals("Hello world", text())
    }

    @Test fun backspaceInAWordAndBeforeIt() {
        type("hello world")
        press("delete", "delete")
        type("k")
        press("space", "delete", "delete")
        assertEquals("Hello wor", text())
    }

    @Test fun twoSpacesMakeAFullStop() {
        type("hello  yes")
        assertEquals("Hello. Yes", text())
    }

    @Test fun aHeldBackspaceRemovesMore() {
        type("hello world how are you")
        hold("delete", 1200)
        type("a")
        val text = text()
        assertTrue(text, "hello world how are you".startsWith(text.lowercase().dropLast(1)) && text.length in 2..22)
    }

    @Test fun aFingerThatSlidesOnTheSpaceBarMovesTheCaret() {
        type("hello world")
        hold("space", 100, across = -150f)
        type("x")
        val text = text()
        assertTrue(text, "x" in text.lowercase().dropLast(1) && text.length == 12)
    }

    @Test fun aWordThatTheKeyboardCorrects() {
        type("i dont know ")
        press("delete")
        text()
    }

    @Test fun aWordIsFoundWithTheKeyForSearching() {
        type("hello world hello")
        editor.tool("search")
        phone.until("the bar has the keyboard") { phone.js("document.activeElement.closest('#search') !== null") }
        Thread.sleep(1000)
        type("hello")
        fun place() = phone.js("document.querySelector('#search output').textContent") as String
        val first = phone.untilDone("the first place") { place().takeIf { it.endsWith("/2") } }
        press("search")
        phone.untilDone("the other place than $first") { place().let { it != first && it.endsWith("/2") } }
    }

    // ---- its keys ----

    private fun all(node: AccessibilityNodeInfo): List<AccessibilityNodeInfo> =
        listOf(node) + (0 until node.childCount).mapNotNull(node::getChild).flatMap(::all)

    private fun keys() = android.windows.firstOrNull { it.type == AccessibilityWindowInfo.TYPE_INPUT_METHOD }?.root?.let(::all).orEmpty()

    private fun place(name: String): Rect {
        var keys = keys()
        try {
            return phone.until("the key $name", 10) {
                keys = keys()
                keys.firstOrNull { key ->
                    val label = "${key.contentDescription ?: key.text}".lowercase()
                    label == name || label == "capital $name" || key.viewIdResourceName?.endsWith("key_pos_$name") == true
                }?.let { Rect().apply(it::getBoundsInScreen) }
            }
        } catch (error: AssertionError) {
            throw AssertionError("${error.message}. There are:\n" + keys.joinToString("\n") {
                "${it.viewIdResourceName} ${it.contentDescription} ${it.text} ${Rect().apply(it::getBoundsInScreen).toShortString()}"
            }, error)
        }
    }

    private fun press(vararg names: String) = names.forEach { name ->
        val place = place(name)
        phone.tapScreen(place.exactCenterX(), place.exactCenterY())
        Thread.sleep(60)
    }

    private fun type(text: String) = press(*text.map { if (it == ' ') "space" else "$it" }.toTypedArray())

    private fun hold(name: String, stay: Long, across: Float = 0f) {
        val place = place(name)
        phone.pressScreen(place.exactCenterX(), place.exactCenterY(), stay, across)
    }

    /** The text of the document, which is also what the keyboard believes it is. */
    private fun text(): String {
        Thread.sleep(700)
        phone.untilQuiet() // keys may wait for the page
        val field = (phone.js("document.getElementById('area_id').value") as String).trim()
        val text = editor.text()
        phone.tell("The document: \"$text\"\nThe field: \"$field\"\n${phone.js("window.testTyped.join('\\n')")}")
        assertEquals("what the keyboard sees", field, text)
        return text
    }
}
