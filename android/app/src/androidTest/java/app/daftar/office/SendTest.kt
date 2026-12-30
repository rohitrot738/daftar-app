package app.daftar.office

import android.content.ComponentName
import android.content.Intent
import android.net.Uri
import android.provider.OpenableColumns
import android.print.PrintManager
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertThrows
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** What leaves the app does so only as the person has said. */
class SendTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    private fun open(name: String) = editor.open(phone.addFile(name, phone.sample("sample.docx")))

    private fun choose(line: Int): Intent {
        phone.sent.clear()
        phone.tap("#file")
        phone.tap(".choices button:nth-child($line)")
        return phone.until("Android's screen for choosing an app") { phone.sent.firstOrNull() }
    }

    @Suppress("DEPRECATION")
    @Test fun theFileGoesToTheChosenAppWithItsNameAndEveryByte() {
        val name = "बिल #1 100% " + "लंबा नाम ".repeat(12) + "😀.docx" // more bytes than the name of a file can have
        open(name)
        val chooser = choose(3)
        val send = chooser.getParcelableExtra<Intent>(Intent.EXTRA_INTENT)!!
        assertEquals(Intent.ACTION_SEND, send.action)
        assertEquals("application/vnd.openxmlformats-officedocument.wordprocessingml.document", send.type)
        assertTrue(send.flags and Intent.FLAG_GRANT_READ_URI_PERMISSION != 0)
        assertEquals(0, send.flags and Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
        val address = send.getParcelableExtra<Uri>(Intent.EXTRA_STREAM)!!
        assertEquals(address, send.clipData!!.getItemAt(0).uri)

        val resolver = phone.activity.contentResolver
        assertArrayEquals(phone.sample("sample.docx"), resolver.openInputStream(address)!!.use { it.readBytes() })
        assertEquals(send.type, resolver.getType(address))
        resolver.query(address, null, null, null, null)!!.use {
            assertTrue(it.moveToFirst())
            assertEquals(name, it.getString(it.getColumnIndexOrThrow(OpenableColumns.DISPLAY_NAME)))
            assertEquals(phone.sample("sample.docx").size, it.getInt(it.getColumnIndexOrThrow(OpenableColumns.SIZE)))
        }
        assertThrows(SecurityException::class.java) { resolver.openOutputStream(address) }
        val provider = phone.activity.packageManager.getProviderInfo(ComponentName(phone.activity, Outgoing::class.java), 0)
        assertFalse("nobody reaches it without being let in", provider.exported)
        // Android itself refuses an app that the person has not chosen.
        assertFalse(phone.shell("content read --uri '$address'").startsWith("PK"))
    }

    @Suppress("DEPRECATION")
    @Test fun thePdfCanBeReadAndHasThePages() {
        open("रिपोर्ट.docx")
        editor.tapText()
        phone.write("नया ")
        val send = choose(4).getParcelableExtra<Intent>(Intent.EXTRA_INTENT)!!
        assertEquals("application/pdf", send.type)
        val address = send.getParcelableExtra<Uri>(Intent.EXTRA_STREAM)!!
        assertEquals("रिपोर्ट.pdf", address.lastPathSegment)
        val pages = phone.activity.contentResolver.openFileDescriptor(address, "r")!!.let { android.graphics.pdf.PdfRenderer(it) }.use { it.pageCount }
        assertEquals(1, pages)
        phone.keep("रिपोर्ट.pdf", phone.activity.contentResolver.openInputStream(address)!!.use { it.readBytes() })
        phone.until("the file is still open and not saved") { phone.js("document.getElementById('file').dataset.status") == "unsaved" }
    }

    @Test fun printingOpensAndroidsScreenWithThePages() {
        open("छपाई.docx")
        phone.tap("#file")
        phone.tap(".choices button:nth-child(5)")
        phone.until("Android's screen for printing") { !phone.activity.hasWindowFocus() && "printspooler" in phone.shell("dumpsys window").lines().filter { "mCurrentFocus" in it }.joinToString() }
        phone.until("the pages have arrived") {
            phone.onMain { phone.activity.getSystemService(PrintManager::class.java)!!.printJobs.firstOrNull()?.info }?.label == "छपाई"
        }
        Thread.sleep(3000)
        phone.picture("printing")
        phone.shell("input keyevent BACK")
        phone.until("the app is back") { phone.activity.hasWindowFocus() }
        assertNotNull(phone.page)
    }
}
