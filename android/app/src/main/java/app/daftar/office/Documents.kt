package app.daftar.office

import android.content.Context
import android.content.Intent
import android.content.pm.PackageManager.PERMISSION_GRANTED
import android.database.Cursor
import android.net.Uri
import android.os.ParcelFileDescriptor
import android.provider.DocumentsContract
import android.provider.DocumentsContract.Document
import android.system.Os
import java.io.File
import java.io.FileOutputStream
import java.io.IOException
import java.io.InputStream
import java.io.SyncFailedException
import java.util.concurrent.ConcurrentHashMap
import org.json.JSONObject

/** The user's own files. id: the address that Android's file picker or another app gave for one, wherever it lies. */
class Documents(private val context: Context) {
    private val resolver = context.contentResolver
    private val made: MutableSet<Uri> = ConcurrentHashMap.newKeySet() // by this app, and still without content

    /** Without this the access to a picked file ends with the app. */
    fun keepAccess(uri: Uri) {
        for (way in intArrayOf(Intent.FLAG_GRANT_READ_URI_PERMISSION, Intent.FLAG_GRANT_WRITE_URI_PERMISSION)) {
            try {
                resolver.takePersistableUriPermission(uri, way)
            } catch (_: SecurityException) { // it was given for now only
            }
        }
    }

    /** A new file is of no use without the content that it was made for. */
    fun expectContent(uri: Uri) {
        if (isEmpty(uri)) made += uri
    }

    /** Takes away a file that was made for content which will not come any more. */
    fun giveUp(uri: Uri) {
        if (made.remove(uri) || isEmpty(uri)) try {
            DocumentsContract.deleteDocument(resolver, uri)
        } catch (_: Exception) { // then it stays
        }
    }

    private fun isEmpty(uri: Uri) = try {
        open(uri.toString()).use { it.read() < 0 }
    } catch (_: Exception) {
        false
    }

    /** @return the FileInfo of the pages: {id, name, size, writable, passing}. null when the file is gone or out of reach */
    fun describe(id: String): JSONObject? {
        val uri = Uri.parse(id)
        val row = try {
            resolver.query(uri, null, null, null, null)
        } catch (_: Exception) { // each app that keeps files says in its own way that one is gone
            null
        }
        return row?.use {
            if (!it.moveToFirst()) return null
            val takesWriting = (it.get(Document.COLUMN_FLAGS, it::getInt) ?: 0) and Document.FLAG_SUPPORTS_WRITE != 0
            val mayWrite = context.checkCallingOrSelfUriPermission(uri, Intent.FLAG_GRANT_WRITE_URI_PERMISSION) == PERMISSION_GRANTED
            JSONObject()
                .put("id", id)
                .put("name", it.get(Document.COLUMN_DISPLAY_NAME, it::getString) ?: uri.lastPathSegment ?: "")
                .put("size", it.get(Document.COLUMN_SIZE, it::getLong) ?: JSONObject.NULL)
                .put("writable", takesWriting && mayWrite)
                .apply { if (resolver.persistedUriPermissions.none { kept -> kept.uri == uri && kept.isReadPermission }) put("passing", true) }
        }
    }

    private fun <T> Cursor.get(column: String, read: (Int) -> T): T? =
        getColumnIndex(column).takeIf { it >= 0 && !isNull(it) }?.let(read)

    fun open(id: String): InputStream = resolver.openInputStream(Uri.parse(id)) ?: throw Fault("gone")

    /** Returns when the document was read again and holds exactly this content. Says otherwise what is wrong. */
    fun write(id: String, content: File) {
        val uri = Uri.parse(id)
        val file = describe(id) ?: throw Fault("gone")
        if (!file.getBoolean("writable")) throw Fault("readonly")
        requireRoom(uri, content.length())
        try {
            val isPlainFile = fill(uri, content)
            // Another app that got the bytes through a pipe may still be putting them away.
            var tries = if (isPlainFile) 1 else 10
            while (!holds(uri, content)) {
                if (--tries == 0) throw Fault("io")
                Thread.sleep(500)
            }
            made -= uri
        } catch (error: Exception) {
            if (uri in made) giveUp(uri)
            throw error
        }
    }

    /** Writing empties a file first, so whether there is room must be known before. */
    private fun requireRoom(uri: Uri, size: Long) {
        try {
            resolver.openFileDescriptor(uri, "r")?.use {
                val disk = Os.fstatvfs(it.fileDescriptor)
                val room = disk.f_bavail * disk.f_frsize + it.statSize
                if (it.statSize < 0 || disk.f_blocks == 0L || size + SPARE <= room) return
            } ?: return
        } catch (_: Exception) { // not on this phone, or it does not tell
            return
        }
        throw Fault("full")
    }

    /** @return whether it is a file on this phone, and not a pipe to another app */
    private fun fill(uri: Uri, content: File): Boolean {
        val target: ParcelFileDescriptor = try {
            resolver.openFileDescriptor(uri, "wt")
        } catch (error: Exception) {
            throw Fault("readonly", error)
        } ?: throw Fault("readonly")
        return target.use {
            val out = FileOutputStream(it.fileDescriptor)
            content.inputStream().use { from -> from.copyTo(out) }
            try {
                it.fileDescriptor.sync()
            } catch (_: SyncFailedException) { // a pipe
            }
            it.statSize >= 0
        }
    }

    private fun holds(uri: Uri, content: File) = try {
        open(uri.toString()).use { a -> content.inputStream().use { b -> same(a, b) } }
    } catch (_: IOException) {
        false
    }

    private fun same(a: InputStream, b: InputStream): Boolean {
        val (one, other) = List(2) { ByteArray(1 shl 16) }
        while (true) {
            val length = a.fill(one)
            if (length != b.fill(other) || !one.contentEquals(other)) return false
            if (length < one.size) return true
        }
    }

    private fun InputStream.fill(bytes: ByteArray): Int {
        var length = 0
        while (length < bytes.size) {
            val more = read(bytes, length, bytes.size - length)
            if (more < 0) break
            length += more
        }
        return length
    }

    private companion object {
        const val SPARE = 1L shl 20 // for what the phone itself writes beside it
    }
}
