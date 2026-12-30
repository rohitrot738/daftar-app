package app.daftar.office

import org.json.JSONObject
import org.junit.Assert.assertEquals
import org.junit.Assert.assertNotEquals
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Rule
import org.junit.Test

/** The menus of a sheet on a phone. The browser tests look at each part of them more closely. */
class SheetMenusTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Before fun openASheetWithAList() {
        editor.startNew("cell")
        val list = "राज्य\tमाह\tरकम\nबिहार\tजन\t100\nकेरल\tजन\t200\nगोवा\tफ़र\t300\nकेरल\tफ़र\t50"
        phone.js("void window.Daftar.paste(window.Asc.editor, ${JSONObject.quote(list)})")
        phone.untilDone("the list is there") { editor.text() == "राज्य" }
    }

    private fun saved(): OfficeFile {
        editor.save()
        return OfficeFile(phone.read(phone.made.single()))
    }

    /** Like $A$1. */
    private fun chosen() = phone.js("window.Asc.editor.asc_getActiveRangeStr(window.Asc.referenceType.A)")

    @Test fun aFingerReachesEveryMenuAndItsEnd() {
        for (id in editor.sheetMenus) {
            editor.menu(id)
            phone.picture("the menu $id of a sheet")
            editor.toItsEnd()
            phone.picture("the end of the menu $id of a sheet")
        }
        phone.shell("input keyevent BACK")
        phone.untilDone("the menu is closed") { phone.js("document.getElementById('menu').hidden") }
    }

    @Test fun cellsAreChosenForAFunction() {
        editor.tapCell(4, 1)
        editor.menu("formulas", "functions", "function-SUM")
        val choose = "#menu [data-tool=arg-number-1] button"
        phone.tap(choose)
        phone.untilQuiet() // the menu makes room for the sheet
        editor.tapCell(2, 2)
        Thread.sleep(700) // or the next touch would belong to this one
        val (x, y) = editor.cell(2, 2)
        phone.drag(x + 30, y + 7, 0.0, 56.0) // the handle at the corner, three rows down
        phone.picture("cells are chosen for a function")
        phone.untilDone("the cells are in the line") { phone.js("document.querySelector('#menu [data-tool=arg-number-1] input').value") == "Sheet1!C2:C5" }
        phone.tap(choose)
        editor.part("functionPut")
        assertEquals("=SUM(C2:C5)", editor.text())
        assertTrue("<f>SUM(C2:C5)</f><v>650</v>" in saved().xml("xl/worksheets/sheet1.xml"))
    }

    @Test fun aWordComesFromTheListBesideACell() {
        editor.tapCell(4, 2)
        editor.menu("data", "check", "checkKind", "checkKind-list")
        editor.writeIn("checkItems", "आम")
        phone.type(key("enter"))
        phone.write("केला")
        phone.picture("the words of a list are written")
        editor.part("checkMake")
        editor.closeMenu()
        editor.tapCell(4, 2)
        val (x, y) = editor.cell(4, 2)
        Thread.sleep(700)
        phone.tap(x + 41, y) // the arrow beside the cell
        editor.part("value-1")
        phone.untilDone("the word is in the cell") { editor.text() == "केला" }
    }

    @Test fun aColumnIsFiltered() {
        editor.menu("home", "asTable", "tableDesign-TableStyleMedium2")
        editor.closeMenu()
        val (x, y) = editor.cell(0, 1)
        phone.tap(x + 23, y) // the button of the column
        editor.part("filterValue-1") // the first one is below "all"
        phone.picture("the filter of a column")
        editor.closeMenu()
        phone.picture("a filtered list")
        val file = saved()
        assertEquals(1, Regex("<row [^>]*hidden=\"(1|true)\"").findAll(file.xml("xl/worksheets/sheet1.xml")).count())
        assertTrue("<filterColumn " in file.xml("xl/tables/table1.xml"))
    }

    @Test fun aPivotTable() {
        editor.menu("insert", "pivot", "pivotMake", "pivotFields", "pivotField-0", "pivotField-2")
        phone.picture("the fields of a pivot table")
        editor.closeMenu()
        phone.picture("a pivot table")
        val table = saved().xml("xl/pivotTables/pivotTable1.xml")
        assertTrue(table, "<rowFields" in table && "<dataField " in table)
    }

    @Test fun theFirstRowStaysWhereItIs() {
        editor.menu("view", "freeze", "freezeRow")
        editor.closeMenu()
        val (x, y) = editor.middle()
        phone.drag(x, y, 0.0, -150.0)
        editor.tapCell(4, 3) // beside the bar of the chosen cells, which is back after the drag
        phone.untilDone("another cell is chosen") { chosen().toString().startsWith("\$E\$") }
        assertNotEquals("the sheet has moved", "\$E\$3", chosen())
        Thread.sleep(700)
        editor.tapCell(0, 1)
        phone.untilDone("the first cell is still there") { chosen() == "\$A\$1" }
        phone.picture("the first row stays")
        assertTrue("state=\"frozen\"" in saved().xml("xl/worksheets/sheet1.xml"))
    }
}
