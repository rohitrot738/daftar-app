package app.daftar.office

import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** Every button under a file is used on a phone, and the saved file has what it did. The browser tests look at each one more closely. */
class ButtonsTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Test fun aDocument() {
        editor.startNew("word")
        use("page", "page") // as it is printed, and back
        use("menu", "menu") // comes and goes
        search()
        editor.tapText()
        editor.tool("style", "heading1")
        line("शीर्षक")
        use("bold", "italic", "underline")
        editor.tool("size", "size-20")
        editor.tool("colour", "colour-FF0000")
        line("सजा")
        use("bullets")
        line("बिंदु")
        use("indent")
        line("अंदर")
        use("outdent", "numbers")
        line("नंबर")
        use("numbers")
        editor.tool("align", "center")
        line("बीच")
        use("table")
        phone.write("सेल")
        editor.tool("table", "rowBelow")
        addPicture()
        phone.picture("a document made with every button")

        val file = saved()
        val xml = file.xml("word/document.xml")
        val paragraphs = Regex("<w:p[ >].*?</w:p>").findAll(xml).map { it.value }.toList()
        fun expect(text: String, vararg looks: String) =
            assertIn(paragraphs.singleOrNull { ">$text<" in it } ?: throw AssertionError("$text is not one line of $paragraphs"), *looks)
        expect("शीर्षक", "<w:pStyle ")
        expect("सजा", "<w:b/>", "<w:i/>", "<w:u w:val=\"single\"", "<w:sz w:val=\"40\"", "<w:color w:val=\"ff0000\"")
        expect("बिंदु", "<w:ilvl w:val=\"0\"", "<w:numId w:val=\"1\"")
        expect("अंदर", "<w:ilvl w:val=\"1\"", "<w:numId w:val=\"1\"")
        expect("नंबर", "<w:ilvl w:val=\"0\"", "<w:numId w:val=\"2\"")
        expect("बीच", "<w:jc w:val=\"center\"")
        assertEquals(4, file.count("word/document.xml", "w:tr"))
        assertTrue("the word is in the table", xml.indexOf("<w:tbl>") < xml.indexOf(">सेल<"))
        assertEquals(1, file.pictures.size)
    }

    @Test fun aSheet() {
        editor.startNew("cell")
        search()
        editor.doubleTapCell(column = 0, row = 1)
        phone.untilKeyboard()
        phone.write("नाम")
        editor.closeCell()
        use("bold", "italic", "underline", "wrap")
        editor.tool("size", "size-14")
        editor.tool("colour", "colour-FF0000")
        editor.tool("fill", "fill-FFFF00")
        editor.tool("align", "center")
        choose("A3")
        phone.tap("#formula") // the line above the cells
        phone.untilKeyboard()
        phone.write("0.5")
        editor.closeCell()
        editor.tool("format", "percent")
        choose("A4")
        use("sum")
        editor.closeCell()
        choose("A5:B5")
        use("merge")
        editor.tool("borders", "allBorders")
        choose("A2")
        editor.tool("rowsColumns", "rowAbove")
        phone.tap("#panel [data-tool=columnLeft]")
        use("rowsColumns") // closes its choices, so that the sheets are in sight again
        phone.tap("#tabs .icon-button") // one more sheet
        phone.tap("#tabs [role=tab]") // back to the first one
        editor.menu("home")
        editor.closeMenu()
        phone.picture("a sheet made with every button")

        val file = saved()
        val cells = file.xml("xl/worksheets/sheet1.xml")
        assertIn(cells, "<c r=\"B1\"", "<f>SUM(B4)</f><v>0.5</v>", "<mergeCell ref=\"B6:C6\"/>")
        assertIn(file.xml("xl/styles.xml"), "<b/><i/><u/><sz val=\"14", "<alignment horizontal=\"center\" wrapText=\"1\"/>",
            "<color indexed=\"2\"/>", "<fgColor indexed=\"5\"/>", "<left style=\"thin\">", "numFmtId=\"9\"")
        assertTrue(file.names.toString(), "xl/worksheets/sheet2.xml" in file.names)
    }

    @Test fun aPresentation() {
        editor.startNew("slide")
        search()
        editor.doubleTapTitle()
        use("bold", "italic", "underline")
        editor.tool("size", "size-40")
        editor.tool("colour", "colour-FF0000")
        phone.write("शीर्षक")
        use("bullets")
        editor.tool("align", "right")
        use("copySlide", "addSlide", "deleteSlide")
        use("slides", "slides") // the list goes and comes
        addPicture()
        use("table")
        editor.menu("home")
        editor.closeMenu()
        phone.picture("a presentation made with every button")
        use("show")
        phone.until("the show on the whole, wide screen") { phone.js("document.getElementById('show') !== null && innerWidth > innerHeight") }
        Thread.sleep(1000)
        phone.picture("the slide show")
        phone.shell("input keyevent BACK")
        phone.until("the show is over") { phone.js("document.getElementById('show') === null && innerWidth < innerHeight") }

        val file = saved()
        val slides = file.names.filter { Regex("ppt/slides/slide\\d+\\.xml").matches(it) }
        assertEquals(listOf("शीर्षक", "शीर्षक"), slides.map(file::text))
        assertIn(file.xml(slides[0]), "sz=\"4000\" b=\"1\" i=\"1\" u=\"sng\"", "FF0000", "algn=\"r\"", "<a:buChar ")
        assertIn(file.xml(slides[1]), "<p:pic>", "<a:tbl>")
        assertEquals(1, file.pictures.size)
    }

    private fun use(vararg ids: String) = ids.forEach { editor.tool(it) }

    /** Opens the bar for searching and closes it. */
    private fun search() {
        use("search")
        phone.untilKeyboard()
        phone.tap("#search button")
        phone.until("the keyboard is gone") { !phone.hasKeyboard }
    }

    private fun line(text: String) {
        phone.write(text)
        phone.type(key("enter"))
    }

    private fun choose(cells: String) = phone.js("void window.Asc.editor.asc_findCell('$cells')")

    private fun addPicture() {
        phone.choices += phone.addFile("फ़ोटो.png", OfficeFile(phone.sample("sample.docx")).pictures.first().toByteArray())
        use("picture")
        phone.until("the picture is in the file") { phone.js("window.Daftar.selection(window.Asc.editor)?.kind") == "object" }
    }

    private fun saved(): OfficeFile {
        assertEquals("buttons that were forgotten here", emptySet<String>(), editor.tools() - editor.used)
        editor.save()
        return OfficeFile(phone.read(phone.made.single()))
    }

    private fun assertIn(text: String, vararg parts: String) = parts.forEach { assertTrue("$it in $text", it in text) }
}
