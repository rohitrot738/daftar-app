package app.daftar.office

import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** A file of the phone is opened, changed and saved in its own place. What was not touched is still in it. */
class OpenEditSaveTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    private fun change(name: String, sample: String, write: () -> Unit): Pair<OfficeFile, OfficeFile> {
        val file = phone.addFile(name, phone.sample(sample))
        editor.open(file)
        assertEquals(name.substringBeforeLast('.'), phone.js("document.getElementById('name').textContent"))
        write()
        editor.save()
        phone.keep(name, phone.read(file))
        return OfficeFile(phone.sample(sample)) to OfficeFile(phone.read(file))
    }

    @Test fun aDocument() {
        val (before, after) = change("मासिक रिपोर्ट.docx", "sample.docx") {
            editor.tapText()
            phone.write("नया ")
        }
        val main = "word/document.xml"
        assertTrue(after.text(main), "नया " in after.text(main))
        assertEquals(before.text(main), after.text(main).replaceFirst("नया ", ""))
        assertEquals(before.count(main, "w:tbl"), after.count(main, "w:tbl"))
        assertEquals(before.pictures, after.pictures)
        assertTrue(after.names.any { it.startsWith("word/header") && "ऊपर की पंक्ति" in after.text(it) })
    }

    @Test fun aSheet() {
        val (_, after) = change("बिक्री.xlsx", "sample.xlsx") {
            editor.doubleTapCell(column = 0, row = 7, rowHeight = 20.0)
            phone.write("नया")
            editor.closeCell()
        }
        val sheet = after.xml("xl/worksheets/sheet1.xml")
        assertTrue(after.names.toString(), "xl/sharedStrings.xml" in after.names)
        for (text in listOf("नया", "माह", "फ़रवरी", "जोड़ा हुआ")) assertTrue(text, text in after.text("xl/sharedStrings.xml"))
        for (part in listOf("SUM(B2:B4)", "<v>1500.5</v>", "ref=\"D1:E1\"", "r=\"A7\"")) assertTrue(part, part in sheet)
        assertTrue(after.names.toString(), after.names.any { it.startsWith("xl/charts/chart") })
        assertTrue("B5*2" in after.xml("xl/worksheets/sheet2.xml"))
    }

    @Test fun aPresentation() {
        val (before, after) = change("भारत.pptx", "sample.pptx") {
            editor.doubleTapTitle()
            editor.tapTitle()
            phone.write("नया ")
        }
        val slides = before.names.filter { Regex("ppt/slides/slide\\d+\\.xml").matches(it) }
        val first = "ppt/slides/slide1.xml"
        assertTrue(after.text(first), "नया " in after.text(first))
        assertEquals(before.text(first), after.text(first).replaceFirst("नया ", ""))
        for (slide in slides - first) assertEquals(before.text(slide), after.text(slide))
    }

    @Test fun aNewFileIsSavedWhereThePersonSays() {
        editor.startNew("word")
        editor.tapText()
        phone.write("पहला दस्तावेज़")
        editor.save()
        val file = phone.made.single()
        assertEquals("पहला दस्तावेज़", OfficeFile(phone.read(file)).text("word/document.xml"))
        phone.tap("#back")
        phone.untilHome()
        assertEquals("नया दस्तावेज़.docx", phone.js("document.querySelector('#recents [data-name]').textContent"))
    }

    /** In English, for the names of the files are in the chosen language too. */
    @Test fun aCopyGetsWhatIsWrittenFromThenOn() {
        phone.tap("#language")
        phone.untilDone("English") { phone.js("document.documentElement.lang") == "en" }
        editor.startNew("word")
        assertEquals("Save", phone.js("document.getElementById('save').textContent"))
        editor.tapText()
        phone.write("one")
        editor.save()
        phone.tap("#file")
        phone.tap(".choices button") // the first: save a copy
        phone.until("the copy is open") { phone.js("document.getElementById('name').textContent") == "New document (copy)" }
        editor.tapText() // behind the word
        phone.write(" two")
        editor.save()
        assertEquals(listOf("one", "one two"), phone.made.map { OfficeFile(phone.read(it)).text("word/document.xml") })
    }

    /** The app writes the whole file anew, without what it does not know. So it asks before. */
    @Test fun theAppTellsWhatWouldBeLost() {
        val before = phone.sample("simpler.docx")
        val file = phone.addFile("पुरानी.docx", before)
        editor.open(file)
        editor.tapText()
        phone.write("नया ")
        phone.tap("#save")
        val question = phone.until("a question") { phone.js("document.querySelector('dialog p')?.textContent") } as String
        assertTrue(question, "अंडरलाइन" in question)
        phone.picture("what would be lost")
        phone.shell("input keyevent BACK") // rather not
        phone.untilDone("the question is gone") { phone.js("document.querySelector('dialog') === null") }
        assertTrue("the file is as it was", before contentEquals phone.read(file))
        assertEquals("unsaved", phone.js("document.getElementById('file').dataset.status"))
    }
}
