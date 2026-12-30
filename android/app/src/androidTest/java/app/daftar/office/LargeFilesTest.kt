package app.daftar.office

import org.json.JSONArray
import org.junit.Rule
import org.junit.Test
import org.junit.runner.RunWith
import org.junit.runners.Parameterized
import org.junit.runners.Parameterized.Parameters

/**
 * Opens, changes and saves the files of tests/sizes, and tells how long that takes and how much memory. Not one of the usual
 * tests: docs/TESTS.md says how to run it.
 */
@RunWith(Parameterized::class)
class LargeFilesTest(private val name: String) {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Test fun openChangeAndSave() {
        val file = phone.addFile(name, "/data/local/tmp/large/$name")
        phone.choices += file
        val opened = seconds {
            phone.tap("#open")
            untilOpen()
        }
        when (name.substringAfterLast('.')) {
            "docx" -> editor.tapText().also { phone.write("नया ") }
            "xlsx" -> editor.doubleTapCell(1, 2).also { phone.write("नया"); editor.closeCell() }
            else -> phone.tap("[data-tool=addSlide]")
        }
        val saved = seconds {
            phone.tap("#save")
            phone.until("the file is saved", MINUTES) { failIfClosed(); phone.js("document.getElementById('file').dataset.status") == "saved" }
        }
        phone.tell("| $name | opens in $opened s | saves in $saved s | ${memory()} |")
    }

    /** The app may ask first whether such a large file is to be opened at all. */
    private fun untilOpen() {
        var hasAsked = false
        phone.until("$name is open", MINUTES) {
            failIfClosed()
            val question = phone.js("document.querySelector('dialog')?.innerText") as String?
            if (question != null && !hasAsked) {
                hasAsked = true
                phone.tell("$name: $question")
                phone.tap("dialog button")
            }
            phone.js("document.getElementById('cover')?.hidden === true")
        }
    }

    /** Android closes the page when it takes too much memory, and the app says so on its first page. */
    private fun failIfClosed() {
        val said = phone.js("location.pathname === '/index.html' ? document.querySelector('dialog')?.innerText : null")
        if (said != null) throw AssertionError("$said")
    }

    private fun seconds(action: () -> Any): Double {
        val begin = System.nanoTime()
        action()
        return (System.nanoTime() - begin) / 100_000_000 / 10.0
    }

    /** The most memory that the part of Android which runs the page had at one time, and that of the phone. */
    private fun memory(): String {
        val process = phone.shell("ps -A -o PID,NAME").lines().last { "sandboxed_process" in it }.trim().substringBefore(' ')
        return listOf("/proc/$process/status" to "VmHWM", "/proc/meminfo" to "MemTotal").joinToString(" of ") { (file, field) ->
            val line = phone.shell("cat $file").lines().firstOrNull { it.startsWith(field) }
            "${line?.filter(Char::isDigit)?.toLong()?.div(1024)} MB"
        }
    }

    companion object {
        private const val MINUTES = 5 * 60

        @JvmStatic
        @Parameters(name = "{0}")
        fun names() = listOf("photos-1.docx", "photos-5.pptx", "photos-20.pptx", "photos-20.docx", "pages-500.docx", "rows-1000.docx", "cells-1.xlsx", "cells-5.xlsx", "cells-20.xlsx")
    }
}
