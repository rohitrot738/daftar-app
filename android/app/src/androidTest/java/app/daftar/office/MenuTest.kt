package app.daftar.office

import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** Two taps choose a word, and the menu beside it copies it for the phone. */
class MenuTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    /** Where the end of the text is. */
    private fun choose(word: String, of: String): Pair<Double, Double> {
        editor.startNew("word")
        editor.tapText()
        phone.write(of)
        phone.untilQuiet()
        val (x, y) = editor.caret()
        phone.doubleTap(x - 10, y)
        phone.untilDone("the word is chosen") { phone.js("window.Asc.editor.asc_GetSelectedText()") == word }
        return x to y
    }

    @Test fun aChosenWordGetsAnotherLook() {
        choose("दो", of = "एक दो")
        editor.tool("bold")
        editor.tool("colour", "colour-FF0000")
        phone.picture("a bold red word")
        editor.save()
        val xml = OfficeFile(phone.read(phone.made.single())).xml("word/document.xml")
        val runs = Regex("<w:r[ >].*?</w:r>").findAll(xml).map { it.value }.toList()
        val (first, second) = listOf("एक", "दो").map { word -> runs.single { word in it } }
        for (look in listOf("<w:b/>", "\"ff0000\"")) {
            assertTrue("$look in $second", look in second)
            assertFalse("$look in $first", look in first)
        }
    }

    @Test fun aWordIsCopiedAndPasted() {
        val (x, y) = choose("दो", of = "एक दो")
        phone.tap(".popup [data-tool=copy]")
        phone.untilQuiet()
        for (time in 1..2) { // the second tap at the caret brings the menu
            phone.tap(x + 10, y)
            Thread.sleep(700)
        }
        phone.tap(".popup [data-tool=paste]")
        phone.untilDone("the caret is behind the second copy") { editor.caret().first > x + 5 }
        assertEquals("एक दोदो", editor.text())
        phone.tap("#undo")
        assertEquals("एक दो", editor.text())
        phone.tap("#redo")
        assertEquals("एक दोदो", editor.text())
    }
}
