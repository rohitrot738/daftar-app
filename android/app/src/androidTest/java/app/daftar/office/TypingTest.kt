package app.daftar.office

import android.graphics.Rect
import android.view.WindowInsets.Type
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** Typing with a keyboard of the phone, in all three kinds of files. */
class TypingTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Test fun hindiThroughARealInputConnection() {
        editor.startNew("word")
        editor.tapText()
        for (word in listOf("न", "नम", "नमस्", "नमस्ते")) phone.type(key("compose", word))
        phone.type(key("commit", "नमस्ते "))
        phone.write("दुनिया क्षत्रिय ज्ञानं")
        assertEquals("नमस्ते दुनिया क्षत्रिय ज्ञानं", editor.text())
    }

    @Test fun theKeyboardChangesAWordThatIsThereAlready() {
        editor.startNew("word")
        editor.tapText()
        phone.write("नमस्ते दुनिया")
        phone.type(key("delete", 1, 0), key("retake", 5), key("compose", "दुनियादारी"), key("commit", "दुनियादारी "))
        phone.type(key("compose", "teh"), key("commit", "the "))
        phone.type(key("delete", 1, 0), key("commit", "। ")) // two spaces make a full stop
        assertEquals("नमस्ते दुनियादारी the।", editor.text())
    }

    @Test fun theKeyboardSeesTheTextAroundTheCaret() {
        editor.startNew("word")
        editor.tapText()
        phone.untilDone("a sentence can begin") { phone.seenByKeyboard == "|" to true }
        phone.write("We met at noon")
        phone.type(key("move", -5))
        phone.untilDone("the caret is in the middle") { phone.seenByKeyboard == "We met at| noon" to false }
        phone.type(key("retake", 2), key("compose", "before"), key("commit", "before"))
        assertEquals("We met before noon", editor.text())
    }

    @Test fun backspaceRemovesOneLetterAtATime() {
        editor.startNew("word")
        editor.tapText()
        phone.write("क्या ")
        phone.type(key("backspace"), key("backspace"))
        phone.write("ों हुआ")
        repeat(3) { phone.type(key("delete", 1, 0)) }
        assertEquals("क्यों", editor.text())
    }

    /** A finger that stays chooses a word. The keyboard stays too, and the next word takes the place of that one. */
    @Test fun aFingerThatStaysOnAWord() {
        editor.startNew("word")
        editor.tapText()
        phone.write("नमस्ते दुनिया")
        phone.untilQuiet()
        val (x, y) = editor.caret()
        phone.hold(x - 10, y)
        phone.untilQuiet()
        assertEquals("दुनिया", phone.js("window.Asc.editor.asc_GetSelectedText()"))
        assertTrue("the menu is open", phone.js("!document.querySelector('.popup').hidden") as Boolean)
        assertTrue("the keyboard is there", phone.hasKeyboard)
        phone.write("भारत")
        assertEquals("नमस्ते भारत", editor.text())
    }

    @Test fun enterBeginsAParagraph() {
        editor.startNew("word")
        editor.tapText()
        phone.write("एक")
        phone.type(key("enter"))
        phone.write("दो")
        phone.type(key("commit", "\n"))
        phone.write("तीन")
        assertEquals(listOf("एक", "दो", "तीन"), editor.text().lines())
    }

    @Test fun twoTapsOpenACell() {
        editor.startNew("cell")
        editor.doubleTapCell(column = 1, row = 2)
        phone.untilKeyboard()
        phone.write("नई दिल्ली")
        editor.closeCell()
        assertEquals("नई दिल्ली", editor.text())
    }

    @Test fun twoTapsOpenATitle() {
        editor.startNew("slide")
        editor.doubleTapTitle()
        phone.write("मेरा प्रेज़ेंटेशन")
        assertEquals("मेरा प्रेज़ेंटेशन", editor.text())
    }

    /** The tools touch the keyboard: nothing of them is under it, and no empty stripe is between. */
    @Test fun toolbarIsAboveTheKeyboard() {
        for (type in listOf("word", "cell", "slide")) {
            editor.startNew(type)
            assertTrue("$type: below are the bars of the phone", gapBelowTools() in -1..1)
            editor.start(type)
            phone.untilKeyboard()
            phone.until("$type: the tools are on the keyboard") { gapBelowTools() in -1..1 }
            phone.picture("$type with the keyboard")
            phone.tap("#back")
            phone.untilHome()
        }
    }

    /** In px of the screen, between the lower edge of the tools and the keyboard, or what else is below. */
    private fun gapBelowTools(): Int {
        val scale = (phone.js("devicePixelRatio") as Number).toDouble()
        val below = (phone.js("innerHeight - document.getElementById('toolbar').getBoundingClientRect().bottom") as Number).toDouble() * scale
        return phone.page!!.let { page -> phone.onMain {
            val window = page.rootView
            val seen = Rect().also(page::getGlobalVisibleRect)
            val inTheWay = window.rootWindowInsets.getInsets(Type.ime() or Type.systemBars()).bottom
            (window.height - inTheWay - seen.bottom + below).toInt()
        } }
    }
}
