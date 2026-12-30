package app.daftar.office

import android.app.Activity
import android.content.pm.PackageManager
import android.graphics.pdf.PdfRenderer
import android.os.Bundle
import android.os.CancellationSignal
import android.os.ParcelFileDescriptor
import android.print.PageRange
import android.print.PrintAttributes
import android.print.PrintAttributes.MediaSize
import android.print.PrintDocumentAdapter
import android.print.PrintDocumentInfo
import android.print.PrintManager
import java.io.File
import java.io.FileOutputStream
import java.io.IOException
import kotlin.concurrent.thread
import kotlin.math.abs

/** Hands a finished PDF to Android's screen for printing, which keeps its pages as they are. */
class Printing private constructor(private val name: String, private val pdf: File, private val pages: Int) : PrintDocumentAdapter() {
    override fun onLayout(before: PrintAttributes?, now: PrintAttributes?, signal: CancellationSignal?, callback: LayoutResultCallback, extras: Bundle?) {
        val info = PrintDocumentInfo.Builder(name).setContentType(PrintDocumentInfo.CONTENT_TYPE_DOCUMENT).setPageCount(pages).build()
        callback.onLayoutFinished(info, before == null)
    }

    override fun onWrite(wanted: Array<out PageRange>?, target: ParcelFileDescriptor, signal: CancellationSignal?, callback: WriteResultCallback) {
        thread {
            try {
                FileOutputStream(target.fileDescriptor).use { out -> pdf.inputStream().use { it.copyTo(out) } }
                callback.onWriteFinished(arrayOf(PageRange.ALL_PAGES))
            } catch (error: IOException) {
                callback.onWriteFailed(error.message)
            }
        }
    }

    override fun onFinish() {
        pdf.delete()
    }

    companion object {
        private val PAPERS = listOf(MediaSize.ISO_A4, MediaSize.NA_LETTER, MediaSize.NA_LEGAL, MediaSize.ISO_A3, MediaSize.ISO_A5)

        fun print(activity: Activity, name: String, content: File) {
            if (!activity.packageManager.hasSystemFeature(PackageManager.FEATURE_PRINTING)) throw Fault("picker")
            val pdf = Outgoing.keep(activity, content)
            val (pages, paper) = PdfRenderer(ParcelFileDescriptor.open(pdf, ParcelFileDescriptor.MODE_READ_ONLY)).use { document ->
                document.pageCount to document.openPage(0).use { paperFor(it.width, it.height) }
            }
            activity.runOnUiThread {
                activity.getSystemService(PrintManager::class.java)!!
                    .print(name, Printing(name, pdf, pages), PrintAttributes.Builder().setMediaSize(paper).build())
            }
        }

        /** @param width in points, 72 to an inch. Android counts in thousandths of an inch */
        private fun paperFor(width: Int, height: Int): MediaSize {
            val (short, long) = listOf(width, height).sorted().map { it * 1000 / 72 }
            val paper = PAPERS.minBy { abs(it.widthMils - short) + abs(it.heightMils - long) }
            return if (width > height) paper.asLandscape() else paper.asPortrait()
        }
    }
}
