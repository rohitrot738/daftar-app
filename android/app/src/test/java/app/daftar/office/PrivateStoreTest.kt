package app.daftar.office

import java.io.File
import kotlin.random.Random
import org.junit.After
import org.junit.Assert.assertArrayEquals
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNull
import org.junit.Assert.assertThrows
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Test

class PrivateStoreTest {
    private lateinit var folder: File
    private lateinit var store: PrivateStore

    @Before fun open() {
        folder = File.createTempFile("store", "").apply { delete(); mkdirs() }
        store = PrivateStore(folder)
    }

    @After fun clean() {
        folder.setWritable(true)
        folder.deleteRecursively()
    }

    private fun write(path: String, vararg pieces: ByteArray) {
        val upload = store.begin()
        pieces.forEach { assertTrue(store.add(upload, it)) }
        store.write(path, upload)
    }

    private fun text(path: String) = store.find(path)?.readText()

    @Test fun `what comes in pieces is one file under its path`() {
        val bytes = Random.nextBytes(100_000)
        write("drafts/1/media/चित्र 1%.png", bytes.copyOfRange(0, 60_000), bytes.copyOfRange(60_000, 100_000))
        assertArrayEquals(bytes, store.find("drafts/1/media/चित्र 1%.png")!!.readBytes())
        assertNull(store.find("drafts/1/media/none.png"))
        assertNull(store.find("drafts/1/media")) // a folder is no file
    }

    @Test fun `an upload that is not finished leaves the old file as it was, and nothing after the next start`() {
        write("settings.json", "old".toByteArray())
        store.add(store.begin(), "half of the new".toByteArray())
        assertEquals("old", text("settings.json"))
        store = PrivateStore(folder)
        assertEquals("old", text("settings.json"))
        assertEquals(listOf("store/settings.json"), folder.walk().filter { it.isFile }.map { it.relativeTo(folder).path }.toList())
    }

    @Test fun `the list has everything below a folder and nothing beside it`() {
        for (path in listOf("a/one/x", "a/one/deep/y", "a/one-more/z")) write(path, path.toByteArray())
        assertEquals(
            listOf("a/one/deep/y" to 12L, "a/one/x" to 7L),
            store.list("a/one").map { it.path to it.size }.sortedBy { it.first },
        )
        assertTrue(store.list("a/one").all { it.modified in System.currentTimeMillis() - 60_000..System.currentTimeMillis() + 2000 })
        assertEquals(emptyList<Any>(), store.list("nothing"))
    }

    @Test fun `removing takes a folder with everything in it, or one file`() {
        for (path in listOf("a/one/x", "a/one/deep/y", "a/one-more/z", "a/w")) write(path, path.toByteArray())
        store.remove("a/one")
        store.remove("a/w")
        store.remove("a/never there")
        assertEquals(listOf("a/one-more/z"), store.list("a").map { it.path })
        assertEquals(1, folder.walk().count { it.isFile })
    }

    @Test fun `no path leads out of the store`() {
        val upload = store.begin()
        for (path in listOf("../x", "/etc/hosts", "a/../../b", "a/..", "", "a//b", "./a", "a/")) {
            for (action in listOf<() -> Unit>({ store.find(path) }, { store.list(path) }, { store.remove(path) }, { store.write(path, upload) }))
                assertEquals(path, "io", assertThrows(Fault::class.java) { action() }.code)
        }
    }

    @Test fun `an upload that could not take a piece takes no other and says why when it is used`() {
        val upload = store.begin()
        assertTrue(store.add(upload, ByteArray(10)))
        store.fileOf(upload).delete()
        store.fileOf(upload).mkdirs() // nobody can write into it any more
        assertFalse(store.add(upload, ByteArray(10)))
        store.fileOf(upload).delete()
        assertFalse(store.add(upload, ByteArray(10)))
        assertEquals("io", assertThrows(Fault::class.java) { store.write("a", upload) }.code)
        assertNull(store.find("a"))
    }

    @Test fun `an upload is used once, whatever becomes of it`() {
        val upload = store.begin()
        store.add(upload, ByteArray(10))
        assertThrows(IllegalStateException::class.java) { store.use(upload) { error("the document is gone") } }
        assertEquals("io", assertThrows(Fault::class.java) { store.write("a", upload) }.code)
        assertEquals(0, folder.walk().count { it.isFile })
    }
}
