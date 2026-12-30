package app.daftar.office

import android.os.ParcelFileDescriptor.AutoCloseInputStream
import androidx.test.platform.app.InstrumentationRegistry
import java.io.ByteArrayInputStream
import java.security.MessageDigest
import org.json.JSONObject
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertTrue
import org.junit.Test

/**
 * The app puts a later version of itself in its own place. Android ends it over that, so android/test-on-emulator.sh runs the two
 * halves one after the other. The later version is the same app with a higher number.
 */
class UpdateItselfTest {
    private val instrumentation = InstrumentationRegistry.getInstrumentation()
    private val app = instrumentation.targetContext
    private fun version() = app.packageManager.getPackageInfo(app.packageName, 0).versionName

    @Test fun leave() {
        PrivateStore(app.filesDir).run { write("letter.txt", begin().also { add(it, "अधूरी चिट्ठी".toByteArray()) }) }
        val apk = AutoCloseInputStream(instrumentation.uiAutomation.executeShellCommand("cat $LATER")).use { it.readBytes() }
        val sum = MessageDigest.getInstance("SHA-256").digest(apk).joinToString("") { "%02x".format(it) }
        val about = JSONObject(mapOf("version" to "99.0.0", "code" to 990000, "size" to apk.size, "sha256" to sum, "oldestAndroid" to 26))
        val updates = Updates(app) { ByteArrayInputStream(if (it == "update.json") "$about".toByteArray() else apk) }
        assertNotNull(updates.find())
        updates.load {}
        updates.install { throw AssertionError("it is still the same app: $it") }
        Thread.sleep(60_000)
    }

    @Test fun comeBack() {
        assertEquals("99.0.0", version())
        assertEquals("अधूरी चिट्ठी", PrivateStore(app.filesDir).find("letter.txt")!!.readText())
        assertTrue(app.packageManager.packageInstaller.mySessions.isEmpty())
        val left = AutoCloseInputStream(instrumentation.uiAutomation.executeShellCommand("find /sdcard/ -name *.apk")).use { it.readBytes().decodeToString() }
        assertEquals("", left.trim())
    }

    private companion object {
        const val LATER = "/data/local/tmp/later.apk"
    }
}
