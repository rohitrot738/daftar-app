package app.daftar.office

import org.json.JSONArray
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Rule
import org.junit.Test

/** Marks that a finger makes in a PDF of the phone, what is written into its form, and what becomes of its pages, get into the file. */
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
        phone.tap("dialog textarea")
        phone.untilKeyboard()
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

    /** What is in fields of the form. */
    private fun values(vararg names: String) = (phone.js("(all => ${JSONArray(names)}.map((name) => String((({ text, isOn }) => text ?? isOn)(all.find((one) => one.name === name)))))(Daftar.fieldsInPdf(Asc.editor))") as JSONArray)
        .let { all -> List(all.length(), all::getString) }

    /** Brings a field into view and touches it. */
    private fun tapField(name: String) {
        val id = phone.js("Daftar.fieldsInPdf(Asc.editor).find((one) => one.name === '$name').id")
        phone.js("void Daftar.goToPdfField(Asc.editor, '$id')")
        phone.untilQuiet()
        val place = phone.js("(({ left, top, right, bottom }, { x, y }) => [x + (left + right) / 2, y + (top + bottom) / 2])(Daftar.pdfFieldSeen(Asc.editor, '$id'), document.getElementById('holder').getBoundingClientRect())") as JSONArray
        phone.tap(place.getDouble(0), place.getDouble(1))
    }

    @Test fun aFormIsFilledInAndSigned() {
        val before = phone.sample("form.pdf")
        val file = phone.addFile("फ़ॉर्म.pdf", before)
        editor.open(file)
        tapField("name")
        phone.tap("dialog input")
        phone.untilKeyboard()
        phone.write("क्षितिज श्रीवास्तव")
        phone.picture("a field of a form")
        phone.tap("dialog .button")
        phone.untilDone("the name is there") { values("name") == listOf("क्षितिज श्रीवास्तव") }
        tapField("agree")
        phone.untilDone("the box is ticked") { values("agree") == listOf("true") }

        tapField("signature")
        phone.tap("dialog .pad") // it is there and lies still
        phone.tap("dialog .pad + .ways [aria-label]:last-child") // the point goes
        val pad = phone.js("(({ x, y, width, height }) => [x + width / 4, y + height / 3, width / 2, height / 3])(document.querySelector('dialog .pad').getBoundingClientRect())") as JSONArray
        phone.drag(pad.getDouble(0), pad.getDouble(1), pad.getDouble(2), pad.getDouble(3))
        phone.picture("signing with a finger")
        phone.tap("dialog .button")
        phone.untilDone("the signature is there") { marks().singleOrNull() == "ink 1A237E" }
        phone.picture("a form with a signature")
        editor.save()

        val after = phone.read(file)
        phone.keep("फ़ॉर्म.pdf", after)
        assertArrayEquals("the old part of the file", before, after.copyOf(before.size))
        phone.tap("#back")
        phone.untilHome()
        editor.open(file)
        assertEquals(listOf("क्षितिज श्रीवास्तव", "true"), values("name", "agree"))
        assertEquals(listOf("ink 1A237E"), marks())
    }

    // ---- its pages ----

    /** How many there are, in the sheet or in the file. */
    private fun pages() = phone.js("document.querySelector('.sheets') ? document.querySelectorAll('.sheets .slide').length : Daftar.pdfPages(Asc.editor).length") as Int
    private fun turns() = (phone.js("Daftar.pdfPages(Asc.editor).map(({ turn }) => turn)") as JSONArray).let { all -> List(all.length(), all::getInt) }
    private fun page(number: Int) = ".sheets .slide[data-page=\"${number - 1}\"]"
    private fun middleOf(selector: String) = (phone.js("(({ x, y, width, height }) => [x + width / 2, y + height / 2])(document.querySelector('$selector').getBoundingClientRect())") as JSONArray)
        .let { it.getDouble(0) to it.getDouble(1) }
    private fun act(id: String) = editor.sheetTool(".sheets ~ .tools", id)

    @Test fun pagesAreTurnedMovedTakenOutAndAdded() {
        val before = phone.sample("pages.pdf")
        val file = phone.addFile("रिपोर्ट.pdf", before)
        editor.open(file)
        editor.tool("arrange")
        phone.untilDone("the pictures are there") { phone.js("document.querySelectorAll('.sheets canvas').length") as Int >= 3 }
        phone.untilQuiet()
        phone.tap(page(1))
        act("right")
        phone.untilDone("the first page lies across") { turns() == listOf(90, 0, 0, 0, 0, 0) }
        val (x, y) = middleOf(page(1))
        val (toX, toY) = middleOf(page(2))
        phone.carry(x, y, toX + 40, toY)
        phone.untilDone("it is the second one") { turns() == listOf(0, 90, 0, 0, 0, 0) }
        phone.picture("the pages of a PDF")
        phone.tap(page(2)) // chosen no more
        phone.tap(page(1))
        act("remove")
        phone.untilDone("a page is gone") { pages() == 5 }

        phone.choices += phone.addFile("दूसरी.pdf", phone.sample("form.pdf"))
        act("add")
        phone.untilDone("the pages of the other one are there") { pages() > 5 }
        val all = pages()
        phone.untilQuiet()
        phone.picture("pages of two PDFs")
        phone.shell("input keyevent BACK")
        phone.untilDone("the sheet is away") { phone.js("document.querySelector('.sheets') === null") }
        editor.save()

        val after = phone.read(file)
        phone.keep("रिपोर्ट.pdf", after)
        assertEquals("the file was written anew", 1, String(after, Charsets.ISO_8859_1).split("%%EOF").size - 1)
        phone.tap("#back")
        phone.untilHome()
        editor.open(file)
        assertEquals(all, pages())
        assertEquals(90, turns()[0])
    }

    @Test fun somePagesBecomeAPdfOfTheirOwn() {
        editor.open(phone.addFile("रिपोर्ट.pdf", phone.sample("pages.pdf")))
        editor.tool("arrange")
        phone.untilDone("the pictures are there") { phone.js("document.querySelectorAll('.sheets canvas').length") as Int >= 3 }
        phone.untilQuiet()
        phone.tap(page(2))
        phone.tap(page(3))
        act("apart")
        val made = phone.until("a new file") { phone.made.singleOrNull()?.takeIf { phone.read(it).isNotEmpty() } }
        val bytes = phone.read(made)
        phone.keep("रिपोर्ट (2-3).pdf", bytes)
        phone.shell("input keyevent BACK")
        phone.untilDone("the sheet is away") { phone.js("document.querySelector('.sheets') === null") }
        phone.tap("#back")
        phone.untilHome()
        editor.open(made)
        assertEquals(2, pages())
    }
}
