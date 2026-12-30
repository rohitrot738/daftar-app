package app.daftar.office

import android.content.ActivityNotFoundException
import android.system.ErrnoException
import android.system.OsConstants
import java.io.FileNotFoundException

/**
 * What the pages know as PlatformError. code: "gone", "readonly", "full", "picker" or "io", and for a new version of the app
 * "offline", "damaged", "refused" or "stopped", see web/js/platform.js.
 */
class Fault(val code: String, cause: Throwable? = null) : Exception(code, cause)

fun codeOf(error: Throwable): String = when {
    error is Fault -> error.code
    error is ActivityNotFoundException -> "picker" // no app here lets one choose a file
    generateSequence(error) { it.cause }.any { it is ErrnoException && it.errno == OsConstants.ENOSPC } -> "full"
    error is SecurityException -> "readonly" // the permission for this file has ended
    error is FileNotFoundException -> "gone" // or out of reach
    else -> "io"
}
