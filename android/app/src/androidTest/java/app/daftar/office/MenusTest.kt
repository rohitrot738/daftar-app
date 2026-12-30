package app.daftar.office

import android.content.Intent
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Rule
import org.junit.Test

/** The menus of a document on a phone. The browser tests look at each part of them more closely. */
class MenusTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Before fun openADocument() {
        editor.startNew("word")
        editor.tapText()
    }

    private fun saved(): OfficeFile {
        editor.save()
        return OfficeFile(phone.read(phone.made.single()))
    }

    @Test fun aFingerReachesEveryMenuAndItsEnd() {
        phone.write("नमस्ते")
        for (id in editor.menus) {
            editor.menu(id)
            phone.picture("the menu $id")
            editor.toItsEnd()
            phone.picture("the end of the menu $id")
        }
        phone.shell("input keyevent BACK")
        phone.untilDone("the menu is closed") { phone.js("document.getElementById('menu').hidden") }
        phone.untilKeyboard() // the person goes on writing
        phone.write(" दुनिया")
        assertEquals("नमस्ते दुनिया", editor.text())
    }

    @Test fun aLinkIsMadeAndOpenedByAnotherApp() {
        editor.menu("insert", "link")
        editor.writeIn("linkAddress", "example.com/a")
        phone.picture("the address of a link is written")
        editor.writeIn("linkText", "हमारी साइट")
        editor.part("linkMake")
        phone.untilQuiet()
        val (x, y) = editor.caret()
        phone.tap(x - 20, y)
        phone.tap(".popup [data-tool=open]")
        phone.until("the question") { phone.js("document.querySelector('dialog[open]')?.textContent.includes('https://example.com/a')") }
        phone.picture("the question before a link is opened")
        assertEquals("nothing leaves before the answer", emptyList<Intent>(), phone.sent)
        phone.tap("dialog[open] .button")
        phone.until("the wish for another app") { phone.sent.isNotEmpty() }
        assertEquals(Intent.ACTION_VIEW to "https://example.com/a", phone.sent.single().run { action to dataString })
    }

    @Test fun aHeaderIsWrittenOnThePage() {
        phone.write("नीचे")
        editor.menu("insert", "header")
        phone.untilKeyboard()
        phone.untilQuiet()
        phone.write("ऊपर")
        phone.picture("a header is written")
        editor.menu("insert", "headerClose")
        val file = saved()
        assertEquals("नीचे", file.text("word/document.xml").trim())
        assertTrue(file.names.toString(), file.names.any { it.startsWith("word/header") && "ऊपर" in file.text(it) })
    }

    @Test fun aFingerDraws() {
        phone.write("नमस्ते")
        editor.menu("draw", "pen1")
        phone.untilQuiet()
        for (across in listOf(80.0, -80.0)) {
            val (x, y) = editor.middle()
            phone.drag(x, y, across, down = 60.0)
        }
        phone.picture("drawn with the finger")
        editor.tool("drawEnd")
        assertEquals(2, saved().count("word/document.xml", "wp:anchor"))
    }

    @Test fun aWordIsReplacedEverywhere() {
        phone.write("कल आज कल ")
        editor.tool("search")
        phone.untilKeyboard()
        phone.write("कल")
        phone.untilDone("the places are counted") { (phone.js("document.querySelector('#search output').textContent") as String).endsWith("/2") }
        phone.tap("#search input[enterkeyhint=done]")
        phone.write("परसों")
        phone.picture("a word is replaced")
        phone.tap("#search .quiet:last-child")
        phone.untilDone("the message") { phone.js("document.querySelector('.toast.shown') !== null") }
        phone.tap("#search button")
        assertEquals("परसों आज परसों", editor.text())
    }

    @Test fun aCopyInAnotherFormat() {
        phone.write("नमस्ते")
        editor.menu("file", "fileAs", "as-odt")
        val copy = phone.until("the copy") { phone.made.firstOrNull()?.takeIf { phone.read(it).isNotEmpty() } }
        assertTrue("$copy", copy.toString().endsWith(".odt"))
        assertTrue("नमस्ते" in OfficeFile(phone.read(copy)).xml("content.xml"))
        assertEquals("the document itself is not saved by this", "unsaved", phone.js("document.getElementById('file').dataset.status"))
    }
}
