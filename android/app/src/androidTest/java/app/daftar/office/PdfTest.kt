package app.daftar.office

import org.json.JSONArray
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Rule
import org.junit.Test

/** Marks that a finger makes in a PDF of the phone get into the file. */
class PdfTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    /** Each with its colour and what was said about it. */
    private fun marks() = (phone.js("Daftar.marksInPdf(Asc.editor).map(({ kind, color, said }) => [kind, color, ...said.map(({ text }) => text)].join(' '))") as JSONArray)
        .let { all -> List(all.length(), all::getString) }

    @Test fun marksAreInTheFile() {
        val before = phone.sample("pages.pdf")
        val file = phone.addFile("रिपोर्ट.pdf", before)
        editor.open(file)
        // Where "This report has six pages." is: see ReceiveTest
        val line = phone.js("(({ x, y, width }) => { const each = (width - 16) / 842; return [x + width / 2 + (125 - 595 / 2) * each, y + 8 + 135 * each]; })(document.getElementById('holder').getBoundingClientRect())") as JSONArray
        val (x, y) = line.getDouble(0) to line.getDouble(1)
        phone.hold(x, y)
        phone.tap(".popup [data-tool=highlight]")
        phone.tap(".popup [data-tool=colour-43A047]")
        phone.untilDone("the mark is green") { marks() == listOf("highlight 43A047") }
        phone.picture("a mark in a PDF")

        editor.tool("draw")
        editor.tool("colour-E53935")
        phone.drag(x, y + 150, 120.0, 40.0)
        phone.untilDone("the stroke is there") { marks().size == 2 }
        phone.picture("drawing in a PDF")
        editor.tool("done")

        editor.tool("note")
        phone.tap(x + 100, y + 60)
        phone.untilKeyboard() // by itself, and the sheet rises with it: a finger on its way to the field would meet something else
        phone.untilQuiet()
        phone.write("यहाँ नक़्शा जोड़ना")
        phone.picture("a note for a PDF")
        phone.tap("dialog .button")
        val all = listOf("highlight 43A047", "note", "ink E53935") // as they lie on the page
        phone.untilDone("the note is there") { marks().size == 3 }
        editor.save()

        val after = phone.read(file)
        phone.keep("रिपोर्ट.pdf", after)
        assertArrayEquals("the old part of the file", before, after.copyOf(before.size))
        phone.tap("#back")
        phone.untilHome()
        editor.open(file)
        val found = marks()
        assertEquals(all, found.map { it.split(" ").take(if (it.startsWith("note")) 1 else 2).joinToString(" ") })
        assertEquals("यहाँ नक़्शा जोड़ना", found[1].split(" ").drop(2).joinToString(" "))
    }
}
