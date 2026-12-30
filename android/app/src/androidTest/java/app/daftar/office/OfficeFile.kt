package app.daftar.office

import java.util.zip.ZipInputStream

/** Looks into a docx, xlsx or pptx without any code of the app. */
class OfficeFile(bytes: ByteArray) {
    private val parts = ZipInputStream(bytes.inputStream()).use { zip ->
        generateSequence { zip.nextEntry }.associate { it.name to zip.readBytes() }
    }
    val names get() = parts.keys

    fun bytes(name: String): ByteArray = parts[name] ?: throw AssertionError("no $name in ${parts.keys}")
    fun xml(name: String) = bytes(name).decodeToString()
    fun count(name: String, tag: String) = Regex("<$tag[ >]").findAll(xml(name)).count()

    /** All text of a document (w:t), a slide (a:t) or the cells (t), one after the other. */
    fun text(name: String) = Regex("<(?:[wa]:)?t(?: [^>]*)?>([^<]*)<").findAll(xml(name)).joinToString("") { it.groupValues[1] }

    /** The pictures, whatever their names are. */
    val pictures get() = parts.filterKeys { "/media/" in it }.values.map { it.toList() }.toSet()
}
