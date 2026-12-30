package app.daftar.office

import android.app.UiAutomation
import android.os.SystemClock
import org.junit.Assert.assertEquals
import org.junit.Assert.assertSame
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** Nothing that was typed is lost when the phone is turned, or when Android needs the room for something else. */
class KeepWorkTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Test fun rotationKeepsTextAndCaret() {
        editor.startNew("word")
        editor.tapText()
        phone.write("एक end")
        phone.type(key("left"), key("left"), key("left")) // before the word "end"
        val activity = phone.activity
        for ((rotation, word) in listOf(UiAutomation.ROTATION_FREEZE_90 to "दो ", UiAutomation.ROTATION_FREEZE_0 to "ढाई ")) {
            val isWide = rotation == UiAutomation.ROTATION_FREEZE_90
            phone.rotate(rotation)
            phone.until("the page is turned") { phone.js("innerWidth > innerHeight") == isWide }
            Thread.sleep(1000) // the page is drawn anew
            phone.picture(if (isWide) "turned" else "turned back")
            phone.untilKeyboard()
            phone.write(word)
        }
        assertEquals("एक दो ढाई end", editor.text())
        assertSame(activity, phone.activity)
    }

    /** Android makes the screen anew for what no app can take itself, such as new colours after the wallpaper has changed. */
    @Test fun aNewScreenKeepsTheOpenFile() {
        editor.startNew("word")
        editor.tapText()
        phone.write("अधूरा ")
        phone.untilDone("the word and its space are there") { phone.seenByKeyboard.first == "अधूरा |" } // what a keyboard sends is on its way for a moment
        val before = phone.activity
        phone.onMain { before.recreate() }
        phone.until("the new screen") { phone.activity !== before && phone.activity.hasWindowFocus() }
        editor.tapText()
        phone.write("काम")
        assertEquals("अधूरा काम", editor.text())
        editor.save() // the way to Android's own screens and back is there, too
        assertEquals("अधूरा काम", OfficeFile(phone.read(phone.made.single())).text("word/document.xml"))
        phone.until("the old screen is gone") { before.isDestroyed }
    }

    /** Android closes the part that runs the page, which needs the most room, before the app itself. */
    @Test fun aClosedPageLosesNothing() {
        editor.startNew("word")
        editor.tapText()
        phone.write("अधूरा काम")
        phone.leaveApp()
        phone.until("the backup") { phone.drafts().isNotEmpty() }
        val page = phone.page!!
        phone.onMain { page.webViewRenderProcess!!.terminate() }
        phone.until("the page is gone") { phone.page == null }

        phone.comeBack()
        phone.untilHome()
        phone.until("a word about it") { phone.js("document.querySelector('dialog h2')?.textContent") }
        phone.picture("after a closed page")
        phone.tap("dialog button")
        phone.tap("#drafts a")
        phone.untilOpen()
        assertEquals("अधूरा काम", editor.text())
    }

    /** Work that is saved leaves no backup, so the first page does not speak of unfinished work. */
    @Test fun savedWorkIsNotOfferedAgain() {
        editor.startNew("word")
        editor.tapText()
        phone.write("पूरा काम")
        editor.save()
        phone.leaveApp()
        SystemClock.sleep(1000)
        phone.comeBack()
        phone.tap("#back")
        phone.untilHome()
        assertTrue(phone.js("document.getElementById('unfinished').hidden") as Boolean)
    }
}
