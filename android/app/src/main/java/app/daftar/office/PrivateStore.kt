package app.daftar.office

import java.io.File
import java.io.FileOutputStream
import java.io.IOException
import java.util.UUID
import java.util.concurrent.ConcurrentHashMap

/**
 * The app's own folder on the phone: backups, recent files, settings. No other app can read it.
 * Whatever changes here changes with one renaming, so that a file is there whole or not at all,
 * also when the phone goes off in the middle.
 */
class PrivateStore(folder: File) {
    class Entry(val path: String, val size: Long, val modified: Long)

    private val files = File(folder, "store")
    private val unfinished = File(folder, "unfinished")
    private val faults = ConcurrentHashMap<String, Throwable>()

    init {
        unfinished.deleteRecursively()
        unfinished.mkdirs()
        files.mkdirs()
    }

    // ---- bytes on their way from the page ----

    /** @return the name of a new upload */
    fun begin(): String {
        val upload = UUID.randomUUID().toString()
        try {
            fileOf(upload).createNewFile()
        } catch (error: IOException) {
            faults[upload] = error
        }
        return upload
    }

    internal fun fileOf(upload: String) = File(unfinished, upload)

    /** @return false when there is no use in sending more. Whoever uses the upload hears why. */
    fun add(upload: String, piece: ByteArray): Boolean {
        if (faults.containsKey(upload)) return false
        return try {
            FileOutputStream(fileOf(upload), true).use { it.write(piece) }
            true
        } catch (error: IOException) {
            faults[upload] = error
            false
        }
    }

    /** Hands out the bytes of an upload, once. After that they are gone. */
    fun <T> use(upload: String, action: (File) -> T): T {
        val file = fileOf(upload)
        try {
            faults.remove(upload)?.let { throw Fault(if (codeOf(it) == "full") "full" else "io", it) }
            if (!file.isFile) throw Fault("io")
            return action(file)
        } finally {
            file.delete()
        }
    }

    // ---- files ----

    fun find(path: String): File? = locate(path).takeIf { it.isFile }

    fun write(path: String, upload: String) = use(upload) { content ->
        FileOutputStream(content, true).use { it.fd.sync() }
        val file = locate(path)
        file.parentFile!!.mkdirs()
        if (!content.renameTo(file)) throw Fault("io")
    }

    fun list(path: String): List<Entry> = locate(path).walkTopDown().filter { it.isFile }
        .map { Entry(it.relativeTo(files).invariantSeparatorsPath, it.length(), it.lastModified()) }.toList()

    fun remove(path: String) {
        val file = locate(path)
        if (!file.exists()) return
        val away = fileOf(UUID.randomUUID().toString())
        if (!file.renameTo(away)) throw Fault("io")
        away.deleteRecursively()
    }

    private fun locate(path: String): File {
        if (path.split('/').any { it.isEmpty() || it == "." || it == ".." }) throw Fault("io")
        return File(files, path)
    }
}
