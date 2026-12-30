package app.daftar.office

import org.junit.Assert.assertEquals
import org.junit.Rule
import org.junit.Test

/**
 * Android ends the whole app while it is in the background. The two halves run one after the other, each
 * with an app process of its own: android/test-on-emulator.sh ends the process in between.
 */
class KilledAppTest {
    @get:Rule val phone = Phone(isNew = false)
    private val editor = Editor(phone)

    @Test fun leave() {
        editor.startNew("word")
        editor.tapText()
        phone.write("बीच में छूटा काम")
        phone.leaveApp()
        phone.until("the backup") { phone.drafts().isNotEmpty() }
    }

    @Test fun comeBack() {
        phone.tap("#drafts a")
        phone.untilOpen()
        assertEquals("बीच में छूटा काम", editor.text())
    }
}
