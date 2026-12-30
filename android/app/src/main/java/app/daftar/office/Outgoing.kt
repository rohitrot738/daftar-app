package app.daftar.office

import android.app.Activity
import android.content.ClipData
import android.content.ComponentName
import android.content.ContentProvider
import android.content.ContentValues
import android.content.Context
import android.content.Intent
import android.database.Cursor
import android.database.MatrixCursor
import android.net.Uri
import android.os.ParcelFileDescriptor
import android.provider.OpenableColumns
import android.webkit.MimeTypeMap
import java.io.File
import java.io.FileNotFoundException
import java.util.UUID

/**
 * Files on their way to an app that the person chooses. Only that app can read such a file, and nobody can change it:
 * Android lets nobody in whom the app has not given the address with the permission.
 * Address: content://<package>.outgoing/<number>/<name>. The file itself has only the number, for a name can be too long for one.
 */
class Outgoing : ContentProvider() {
    override fun onCreate() = true

    override fun openFile(uri: Uri, mode: String): ParcelFileDescriptor {
        if (mode != "r") throw SecurityException("only for reading")
        return ParcelFileDescriptor.open(find(uri), ParcelFileDescriptor.MODE_READ_ONLY)
    }

    override fun getType(uri: Uri): String =
        MimeTypeMap.getSingleton().getMimeTypeFromExtension(uri.lastPathSegment!!.substringAfterLast('.', "")) ?: "application/octet-stream"

    override fun query(uri: Uri, columns: Array<String>?, selection: String?, values: Array<String>?, order: String?): Cursor {
        val known = mapOf(OpenableColumns.DISPLAY_NAME to uri.lastPathSegment, OpenableColumns.SIZE to find(uri).length())
        val asked = (columns ?: known.keys.toTypedArray()).filter { it in known }
        return MatrixCursor(asked.toTypedArray(), 1).apply { addRow(asked.map { known[it] }) }
    }

    private fun find(uri: Uri): File {
        val number = uri.pathSegments.firstOrNull().orEmpty()
        val file = File(folder(context!!), number)
        if (!NUMBER.matches(number) || !file.isFile) throw FileNotFoundException("$uri")
        return file
    }

    override fun insert(uri: Uri, values: ContentValues?) = throw UnsupportedOperationException()
    override fun update(uri: Uri, values: ContentValues?, selection: String?, arguments: Array<String>?) = throw UnsupportedOperationException()
    override fun delete(uri: Uri, selection: String?, arguments: Array<String>?) = throw UnsupportedOperationException()

    companion object {
        private val NUMBER = Regex("[0-9a-f-]{36}")
        private const val DAY = 24 * 60 * 60 * 1000L

        private fun folder(context: Context) = File(context.cacheDir, "outgoing")

        /** Moves the content there. Another app may read it later, so it stays for a day at least. */
        fun keep(context: Context, content: File): File {
            val folder = folder(context).apply { mkdirs() }
            folder.listFiles()?.filter { it.lastModified() < System.currentTimeMillis() - DAY }?.forEach { it.delete() }
            val file = File(folder, UUID.randomUUID().toString())
            if (!content.renameTo(file)) content.copyTo(file)
            file.setLastModified(System.currentTimeMillis())
            return file
        }

        /** Opens Android's screen for choosing an app that takes the file. */
        fun send(activity: Activity, name: String, type: String, content: File) {
            val address = Uri.Builder().scheme("content").authority("${activity.packageName}.outgoing")
                .appendPath(keep(activity, content).name).appendPath(name).build()
            val send = Intent(Intent.ACTION_SEND).setType(type)
                .putExtra(Intent.EXTRA_STREAM, address)
                .putExtra(Intent.EXTRA_TITLE, name)
                .addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
            send.clipData = ClipData.newRawUri(name, address) // the permission goes with it
            val chooser = Intent.createChooser(send, null)
                .putExtra(Intent.EXTRA_EXCLUDE_COMPONENTS, arrayOf(ComponentName(activity, MainActivity::class.java))) // the file is open here already
                .addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
            activity.startActivity(chooser)
        }
    }
}
