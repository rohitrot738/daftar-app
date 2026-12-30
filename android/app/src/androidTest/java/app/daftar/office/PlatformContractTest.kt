package app.daftar.office

import android.content.Intent
import android.net.Uri
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Before
import org.junit.Rule
import org.junit.Test

/** What the pages ask of the phone, asked by a page of the app itself. */
class PlatformContractTest {
    @get:Rule val phone = Phone()

    @Before fun getPlatform() {
        phone.run("window.platform = await (await import(location.origin + '/js/platform.js')).getPlatform()")
    }

    /** The same suite as for the browser version and for the fake one. */
    @Test fun platformContract() {
        val readonly = phone.addFile("सिर्फ़ पढ़ने के लिए.docx", byteArrayOf(1, 2, 3), "readonly")
        val full = phone.addFile("भरा फ़ोन.docx", byteArrayOf(1, 2, 3), "full")
        val gone = phone.addFile("हटाई हुई.docx", byteArrayOf(1, 2, 3)).also(phone::remove)
        phone.js("(() => { ${phone.sample("platform-contract.js").decodeToString()} })()")
        val count = phone.js("""(window.contract = window.platformContract(window.platform, {
            readonly: async () => '$readonly', gone: async () => '$gone', full: async () => '$full',
        })).length""") as Int
        val faults = (0 until count).mapNotNull { i ->
            try {
                phone.run("await window.contract[$i].run()")
                null
            } catch (error: AssertionError) {
                "${phone.js("window.contract[$i].name")}: ${error.message}"
            }
        }
        assertEquals("", faults.joinToString("\n"))
        assertEquals(12, count)
    }

    @Test fun anAppThatTakesTheFileThroughAPipeHasItWhenTheAppSaysSo() {
        val file = phone.addFile("ड्राइव.docx", byteArrayOf(1, 2, 3), "slow")
        phone.run("await window.platform.writeFile('$file', new Uint8Array(300_000).fill(7))")
        assertArrayEquals(ByteArray(300_000) { 7 }, phone.read(file))
    }

    @Test fun anAppThatLosesAPartOfTheFileIsNoticed() {
        val file = phone.addFile("आधी.docx", byteArrayOf(1, 2, 3), "half")
        assertEquals("io", faultOf("window.platform.writeFile('$file', new Uint8Array(1000).fill(7))"))
    }

    @Test fun aNewFileThatCannotBeFilledIsTakenAway() {
        val file = phone.addFile("नई.docx", kind = "full")
        phone.choices += file
        phone.run("window.file = await window.platform.createFile('नई.docx', 'application/zip')")
        assertEquals("full", faultOf("window.platform.writeFile(window.file.id, new Uint8Array(1000).fill(7))"))
        assertFalse(phone.has(file))
    }

    @Test fun onlyAddressesOfTheWebNumbersAndLettersLeaveTheApp() {
        for ((address, action) in listOf(
            "https://example.com/a?b=1#c" to Intent.ACTION_VIEW, "HTTP://example.com/" to Intent.ACTION_VIEW, "mailto:a@example.com" to Intent.ACTION_SENDTO, "tel:+919800000000" to Intent.ACTION_DIAL,
        )) {
            phone.sent.clear()
            phone.run("await window.platform.openLink('$address')")
            assertEquals(action, phone.sent.single().action)
            assertEquals(Uri.parse(address).normalizeScheme(), phone.sent.single().data)
        }
        phone.sent.clear()
        for (address in listOf("file:///sdcard/a.docx", "content://a/b", "javascript:alert(1)", "intent://a#Intent;end", ""))
            assertEquals(address, "io", faultOf("window.platform.openLink('$address')"))
        assertEquals(emptyList<Intent>(), phone.sent)
    }

    @Test fun severalFilesCanBeChosenAtOnce() {
        phone.manyChoices += listOf(phone.addFile("क.png", byteArrayOf(1)), phone.addFile("ख.png", byteArrayOf(2)))
        phone.manyChoices += emptyList<Uri>()
        assertEquals("क.png ख.png", phone.run("return (await window.platform.pickFiles('image')).map(({ name }) => name).join(' ')"))
        assertEquals(0, phone.run("return (await window.platform.pickFiles('image')).length"))
    }

    @Test fun soundAndVideoCanBeChosen() {
        phone.choices += listOf(phone.addFile("फ़िल्म.mp4", byteArrayOf(1, 2)), phone.addFile("गाना.mp3", byteArrayOf(3)))
        assertEquals("फ़िल्म.mp4", phone.run("return (await window.platform.pickFile('video')).name"))
        assertEquals("गाना.mp3", phone.run("return (await window.platform.pickFile('sound')).name"))
    }

    @Test fun goingBackFromTheChoiceOfAFileGivesNone() {
        phone.choices += listOf(null, null)
        assertNull(phone.run("return await window.platform.pickFile('document')"))
        assertNull(phone.run("return await window.platform.createFile('नई.docx', 'application/zip')"))
    }

    private fun faultOf(promise: String) = phone.run("return await $promise.then(() => 'no fault', ({ code }) => code)")
}
