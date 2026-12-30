package app.daftar.office

import android.content.Context
import android.os.Build
import androidx.test.platform.app.InstrumentationRegistry
import java.io.File
import java.io.IOException
import java.io.InputStream
import java.security.MessageDigest
import java.util.concurrent.CompletableFuture
import java.util.concurrent.TimeUnit
import org.json.JSONObject
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNull
import org.junit.Assert.assertThrows
import org.junit.Assert.assertTrue
import org.junit.Test

/** How the app gets a new version of itself, with a place to load from that is not the internet. */
class UpdatesTest {
    private val instrumentation = InstrumentationRegistry.getInstrumentation()
    private val app: Context = instrumentation.targetContext
    @Suppress("DEPRECATION")
    private val ownCode = app.packageManager.getPackageInfo(app.packageName, 0).versionCode

    private fun about(apk: ByteArray, code: Int = ownCode + 1, sum: String = sumOf(apk), oldestAndroid: Int = 26) =
        JSONObject(mapOf("version" to "0.99.0", "code" to code, "size" to apk.size, "sha256" to sum, "oldestAndroid" to oldestAndroid)).toString().toByteArray()
    private fun sumOf(apk: ByteArray) = MessageDigest.getInstance("SHA-256").digest(apk).joinToString("") { "%02x".format(it) }
    private fun updates(about: ByteArray, apk: InputStream = "".byteInputStream()) = Updates(app) {
        when (it) {
            "update.json" -> about.inputStream()
            "daftar-0.99.0.apk" -> apk
            else -> throw AssertionError("nobody has published $it")
        }
    }
    private fun codeOfFault(act: () -> Unit) = assertThrows(Fault::class.java, act).code
    /** Android clears away a moment later. */
    private fun assertWaiting(count: Int) {
        val end = System.currentTimeMillis() + 10_000
        while (sessions() != count && System.currentTimeMillis() < end) Thread.sleep(100)
        assertEquals(count, sessions())
    }
    private fun sessions() = app.packageManager.packageInstaller.mySessions.size

    @Test fun onlyWhatIsNewerAndForThisPhoneIsFound() {
        val apk = ByteArray(9)
        assertEquals("0.99.0", updates(about(apk)).find()!!.getString("version"))
        assertNull(updates(about(apk, code = ownCode)).find())
        assertNull(updates(about(apk, code = ownCode - 1)).find())
        assertNull(updates(about(apk, oldestAndroid = Build.VERSION.SDK_INT + 1)).find())
        assertEquals("gone", codeOfFault { updates(about(apk, code = ownCode)).load {} })
    }

    @Test fun nothingIsLeftOfWhatDidNotComeAsItShould() {
        val apk = ByteArray(300_000) { it.toByte() }
        val broken = object : InputStream() {
            override fun read(): Int = throw IOException("the line is gone")
            override fun read(to: ByteArray, at: Int, count: Int): Int = throw IOException("the line is gone")
        }
        assertEquals("offline", codeOfFault { Updates(app) { throw IOException("no line") }.find() })
        assertEquals("offline", codeOfFault { updates(about(apk), broken).load {} })
        assertEquals("damaged", codeOfFault { updates(about(apk), apk.copyOf(200_000).inputStream()).load {} })
        assertEquals("damaged", codeOfFault { updates(about(apk), (apk + 1).inputStream()).load {} })
        assertEquals("damaged", codeOfFault { updates(about(apk, sum = sumOf(ByteArray(1))), apk.inputStream()).load {} })
        assertWaiting(0)
    }

    @Test fun thePersonCanStopIt() {
        val apk = ByteArray(300_000)
        lateinit var updates: Updates
        updates = updates(about(apk), apk.inputStream())
        val seen = mutableListOf<Int>()
        assertEquals("stopped", codeOfFault { updates.load { seen += it; if (it > 40) updates.drop() } })
        assertTrue("$seen", seen.last() < 100)
        assertWaiting(0)

        val other = updates(about(apk), apk.inputStream())
        other.load { seen += it }
        assertEquals(100, seen.last())
        assertWaiting(1)
        other.drop()
        assertWaiting(0)
    }

    @Test fun androidRefusesWhatIsNotThisApp() {
        val apk = File(instrumentation.context.packageCodePath).readBytes() // the app with the tests
        val updates = updates(about(apk), apk.inputStream()).also { it.load {} }
        val answer = CompletableFuture<Result<Boolean>>()
        updates.install(answer::complete)
        assertEquals("refused", (answer.get(60, TimeUnit.SECONDS).exceptionOrNull() as Fault).code)
        assertWaiting(0)
    }
}
