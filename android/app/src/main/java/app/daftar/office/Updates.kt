package app.daftar.office

import android.app.PendingIntent
import android.content.BroadcastReceiver
import android.content.Context
import android.content.Intent
import android.content.pm.PackageInstaller
import android.content.pm.PackageInstaller.SessionParams
import android.os.Build
import android.util.Log
import java.io.IOException
import java.io.InputStream
import java.net.URL
import java.security.MessageDigest
import javax.net.ssl.HttpsURLConnection
import org.json.JSONObject

/**
 * New versions of the app itself. Nothing else in the app goes to the internet, and this only fetches two files from where the
 * app is published: it sends nothing about the phone, the person or their files.
 * The new APK goes straight into the hands of Android and never lies among the person's files. Android takes it only if it is
 * signed like this one, and afterwards neither that APK nor the version before is left on the phone.
 * @param open  gives a file from there
 */
class Updates(private val context: Context, private val open: (name: String) -> InputStream = ::published) {
    private class Release(about: JSONObject) {
        val code = about.getLong("code")
        val size = about.getLong("size")
        val sum: String = about.getString("sha256")
        val oldestAndroid = about.getInt("oldestAndroid")
        val file = "daftar-${about.getString("version")}.apk"
    }

    private val installer = context.packageManager.packageInstaller
    private var newest: Release? = null
    private var isWanted = false
    private var loaded: Int? = null // the session that holds the whole APK

    /** @return what is said there about the version, if it is newer than this one and for this phone */
    fun find(): JSONObject? {
        val about = JSONObject(online { open("update.json").use { it.readBytes() } }.decodeToString())
        newest = Release(about).takeIf { it.code > ownCode() && it.oldestAndroid <= Build.VERSION.SDK_INT }
        return about.takeIf { newest != null }
    }

    /** Loads the version that find() has found. @param tell  gets how much is there, in percent */
    fun load(tell: (Int) -> Unit) {
        if (newest == null) find()
        val release = newest ?: throw Fault("gone")
        drop()
        installer.mySessions.forEach { runCatching { installer.abandonSession(it.sessionId) } } // of a time before, when the app was closed over it
        synchronized(this) { isWanted = true }
        val session = installer.createSession(SessionParams(SessionParams.MODE_FULL_INSTALL).apply {
            setAppPackageName(context.packageName)
            setSize(release.size)
            if (Build.VERSION.SDK_INT >= 31) setRequireUserAction(SessionParams.USER_ACTION_NOT_REQUIRED) // the person has just asked for it
        })
        try {
            fill(session, release, tell)
            synchronized(this) {
                if (!isWanted) throw Fault("stopped")
                loaded = session
            }
        } catch (error: Throwable) {
            installer.abandonSession(session)
            throw error
        }
    }

    private fun fill(id: Int, release: Release, tell: (Int) -> Unit) = installer.openSession(id).use { session ->
        val sum = MessageDigest.getInstance("SHA-256")
        var size = 0L
        online { open(release.file) }.use { from ->
            session.openWrite("daftar.apk", 0, release.size).use { to ->
                val piece = ByteArray(1 shl 16)
                var percent = -1
                while (true) {
                    val count = online { from.read(piece) }
                    if (count < 0) break
                    if (!synchronized(this) { isWanted }) throw Fault("stopped")
                    size += count
                    if (size > release.size) throw Fault("damaged")
                    sum.update(piece, 0, count)
                    to.write(piece, 0, count)
                    val now = (size * 100 / release.size).toInt()
                    if (now != percent) tell(now)
                    percent = now
                }
                session.fsync(to)
            }
        }
        if (size != release.size || sum.digest().joinToString("") { "%02x".format(it) } != release.sum) throw Fault("damaged")
    }

    /** The person does not want it any more. What was loaded of it goes away. */
    @Synchronized
    fun drop() {
        isWanted = false
        loaded?.let(installer::abandonSession)
        loaded = null
    }

    /**
     * Android puts the version that is loaded in the place of this one, and ends the app for that. Unless it has done so before
     * from here, it asks the person first.
     * @param then  gets false when the person said no
     */
    fun install(then: (Result<Boolean>) -> Unit) {
        try {
            val id = synchronized(this) { loaded.also { loaded = null } } ?: throw Fault("gone")
            Answer.then = then
            val flags = PendingIntent.FLAG_UPDATE_CURRENT or if (Build.VERSION.SDK_INT >= 31) PendingIntent.FLAG_MUTABLE else 0 // Android writes its answer into it
            val answer = PendingIntent.getBroadcast(context, id, Intent(context, Answer::class.java), flags)
            installer.openSession(id).use { it.commit(answer.intentSender) }
        } catch (error: Exception) {
            then(Result.failure(error))
        }
    }

    /** What Android says about it. Only Android can reach this: other apps must not be able to have a screen opened here. */
    class Answer : BroadcastReceiver() {
        override fun onReceive(context: Context, intent: Intent) {
            val status = intent.getIntExtra(PackageInstaller.EXTRA_STATUS, PackageInstaller.STATUS_FAILURE)
            Log.i("Daftar", "the update: $status ${intent.getStringExtra(PackageInstaller.EXTRA_STATUS_MESSAGE)}")
            if (status == PackageInstaller.STATUS_PENDING_USER_ACTION) {
                @Suppress("DEPRECATION")
                val question = intent.getParcelableExtra<Intent>(Intent.EXTRA_INTENT)!!
                return context.startActivity(question.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK))
            }
            val then = then ?: return
            Companion.then = null
            then(when (status) {
                PackageInstaller.STATUS_SUCCESS -> Result.success(true)
                PackageInstaller.STATUS_FAILURE_ABORTED -> Result.success(false)
                PackageInstaller.STATUS_FAILURE_STORAGE -> Result.failure(Fault("full"))
                else -> Result.failure(Fault("refused"))
            })
        }

        companion object {
            @Volatile var then: ((Result<Boolean>) -> Unit)? = null
        }
    }

    @Suppress("DEPRECATION")
    private fun ownCode() = context.packageManager.getPackageInfo(context.packageName, 0).run { if (Build.VERSION.SDK_INT >= 28) longVersionCode else versionCode.toLong() }

    private inline fun <T> online(act: () -> T): T = try {
        act()
    } catch (error: IOException) {
        throw Fault("offline", error)
    }
}

/** What scripts/publish.sh has put there. Some providers in India block the first address, and the second one serves only so many in an hour. */
private fun published(name: String): InputStream = try {
    load("https://raw.githubusercontent.com/rohitrot738/daftar-app/main/app/$name")
} catch (blocked: IOException) {
    load("https://api.github.com/repos/rohitrot738/daftar-app/contents/app/$name?ref=main")
}

private fun load(address: String): InputStream {
    val line = URL(address).openConnection() as HttpsURLConnection
    line.connectTimeout = 10_000
    line.readTimeout = 20_000
    line.useCaches = false
    line.setRequestProperty("User-Agent", "Daftar") // else it would name the phone
    line.setRequestProperty("Accept", "application/vnd.github.raw") // from the second address: the file itself, not a text about it
    return line.inputStream
}
