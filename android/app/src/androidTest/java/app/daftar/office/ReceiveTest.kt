package app.daftar.office

import android.content.Intent
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** Files that other apps open with ours, as WhatsApp and Gmail do: through Android, for now only, and only for reading. */
class ReceiveTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    private fun untilShown(name: String) {
        phone.until("$name is open") { phone.js("document.getElementById('name')?.textContent") == name }
        phone.untilOpen()
    }

    @Test fun aFileFromAnotherAppOpensAndIsSavedAsACopy() {
        val before = phone.activity
        val file = phone.pass("चिट्ठी.docx", phone.sample("sample.docx"), "$OFFICE.wordprocessingml.document", Intent.ACTION_VIEW)
        untilShown("चिट्ठी")
        assertFalse("the same screen, not a second one", before.isDestroyed || before.isFinishing)
        editor.tapText()
        phone.write("नया ")
        phone.tap("#save")
        phone.tap("dialog .button") // save a copy
        phone.until("the copy is saved") { phone.js("document.getElementById('file').dataset.status") == "saved" }
        assertArrayEquals(phone.sample("sample.docx"), phone.read(file))
        assertEquals(1, phone.made.size)

        phone.tap("#back")
        phone.untilHome()
        assertEquals("चिट्ठी (कॉपी).docx", phone.js("[...document.querySelectorAll('#recents b')].map((name) => name.textContent).join()"))
    }

    @Test fun anOldFileFromAnotherAppIsSavedAsANewOne() {
        phone.pass("पुरानी.doc", phone.sample("old.doc"), "application/msword", Intent.ACTION_VIEW)
        untilShown("पुरानी")
        editor.tapText()
        phone.write("नया ")
        phone.tap("#save")
        phone.tap("dialog .button") // save a copy
        phone.until("the copy is saved") { phone.js("document.getElementById('file').dataset.status") == "saved" }
        val text = OfficeFile(phone.read(phone.made.single())).text("word/document.xml")
        assertTrue(text, "नया" in text && "यह एक परीक्षण दस्तावेज़ है" in text)
    }

    @Test fun aFileWithAPasswordOpensWithIt() {
        phone.pass("वेतन.docx", phone.sample("password.docx"), "$OFFICE.wordprocessingml.document", Intent.ACTION_VIEW)
        phone.tap("dialog input") // no finger has been on this page yet, and only then does a browser show the keyboard by itself
        phone.untilKeyboard()
        phone.type(key("commit", "4321"), key("done"))
        phone.until("the word that it is wrong") { phone.js("document.querySelector('dialog p')?.textContent.includes('पासवर्ड नहीं है')") }
        phone.untilKeyboard()
        phone.picture("the question for a password")
        phone.type(key("commit", "1234"))
        phone.tap("dialog .button") // in sight above the keyboard
        phone.untilOpen()
        assertEquals("वेतन", phone.js("document.getElementById('name').textContent"))
    }

    @Test fun aSentFileWaitsUntilThePersonHasDecidedAboutUnsavedWork() {
        editor.startNew("word")
        editor.tapText()
        phone.write("मेरा काम ")
        phone.pass("हिसाब.xlsx", phone.sample("sample.xlsx"), "application/octet-stream", Intent.ACTION_SEND)
        phone.tap("dialog .button") // save
        untilShown("हिसाब")
        assertEquals(1, phone.made.size)
    }
}

private const val OFFICE = "application/vnd.openxmlformats-officedocument"
