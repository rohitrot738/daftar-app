package app.daftar.office

import android.net.Uri
import org.json.JSONArray

/** What a person does in an open file. */
class Editor(private val phone: Phone) {
    fun startNew(type: String) {
        phone.tap(".cover[data-type=$type]")
        phone.untilOpen()
    }

    /** Opens a file with the button of the first page. */
    fun open(file: Uri) {
        phone.choices += file
        phone.tap("#open")
        phone.untilOpen()
    }

    // ---- places. Each comes with the keyboard ----

    fun start(type: String) = when (type) {
        "word" -> tapText()
        "cell" -> doubleTapCell(0, 1)
        else -> doubleTapTitle()
    }

    /** The first lines of a document. */
    fun tapText() {
        touchText()
        phone.untilKeyboard()
    }

    /** The middle of what is seen of the file. */
    fun middle(): Pair<Double, Double> {
        val (left, top, width, height) = box("#holder")
        return left + width / 2 to top + height / 2
    }

    fun touchText() {
        val (left, top, width) = box("#holder")
        phone.tap(left + width / 2, top + 160)
    }

    /** @param column 0 for A  @param row 1 for the first  @param rowHeight as in a new sheet, in px */
    fun doubleTapCell(column: Int, row: Int, rowHeight: Double = 18.7) {
        val (x, y) = cell(column, row, rowHeight)
        phone.doubleTap(x, y)
        phone.untilDone("the cell is open") { phone.js("document.documentElement.dataset.editing") == "true" }
    }

    fun tapCell(column: Int, row: Int) = cell(column, row).let { (x, y) -> phone.tap(x, y) }

    /** Its middle. */
    fun cell(column: Int, row: Int, rowHeight: Double = 18.7): Pair<Double, Double> {
        val (left, top) = box("#holder")
        return left + 58 + 64 * column to top + 19 + rowHeight * (row - 0.5)
    }

    fun closeCell() {
        phone.tap("#done")
        phone.until("the cell is closed") { phone.js("document.documentElement.dataset.editing") == "false" }
    }

    /** Where the caret is. */
    fun caret(): Pair<Double, Double> {
        val caret = phone.js("window.Daftar.selection(window.Asc.editor).box") as JSONArray
        val (left, top) = box("#holder")
        return left + caret.getDouble(0) to top + (caret.getDouble(1) + caret.getDouble(3)) / 2
    }

    /** Opens the title of the slide. Chooses the word under the finger, if there is one. */
    fun doubleTapTitle() {
        phone.untilQuiet() // a keyboard that has just gone gives its room back, and the slide moves
        val (x, y) = title()
        phone.doubleTap(x, y)
        phone.untilKeyboard()
    }

    /** Puts the caret into the open title. */
    fun tapTitle() {
        Thread.sleep(600) // or it would belong to the taps before
        phone.untilQuiet() // the keyboard moves the slide when it comes
        val (x, y) = title()
        phone.tap(x, y)
        Thread.sleep(600)
    }

    private fun title(): Pair<Double, Double> {
        val (left, top, width, height) = box("#id_main_view")
        return left + width / 2 to top + height / 2 - 35
    }

    private fun box(selector: String): List<Double> {
        val box = phone.untilDone("$selector is there") {
            phone.js("((box) => box ? [box.left, box.top, box.width, box.height] : null)(document.querySelector('$selector')?.getBoundingClientRect())") as JSONArray?
        }
        return List(4, box::getDouble)
    }

    // ---- buttons ----

    /** Every button that was used, for a test that wants to forget none. */
    val used = mutableSetOf<String>()

    /** Taps a button of the row under the file, and one of its choices in the row above it. */
    fun tool(id: String, choice: String? = null) {
        pressTool("#toolbar", id)
        if (choice != null) pressTool("#panel", choice)
    }

    /** A tool in the row of a sheet. */
    fun sheetTool(row: String, id: String) = pressTool(row, id)

    private fun pressTool(row: String, id: String) {
        press("$row [data-tool=$id]", within = row)
        used += id
    }

    private fun press(button: String, within: String) {
        reach(button, within)
        val clicks = phone.js("window.testClicks") as Int
        phone.tap(button)
        // Nobody types before the button has done its work. A letter that comes in between would end the open word.
        phone.untilDone("the page has heard of $button") { phone.js("window.testClicks > $clicks") }
    }

    /** When it is out of sight, the finger moves the row or the panel first. */
    private fun reach(element: String, within: String) {
        var last = emptyList<Double>()
        var stays = 0 // how often a finger has moved nothing
        for (turn in 1..150) { // with the largest letters a menu is long
            val now = box(element)
            stays = if (now == last) stays + 1 else 0
            if (stays == 5) break
            last = now
            val (left, top, width, height) = now
            val (roomLeft, roomTop, roomWidth, roomHeight) = box(within)
            val across = way(left - roomLeft, width, roomWidth)
            val down = way(top - roomTop, height, roomHeight)
            if (across == 0.0 && down == 0.0) return
            phone.drag(roomLeft + (roomWidth - across) / 2, roomTop + (roomHeight - down) / 2, across, down)
            phone.untilDone("$within rests") { val last = box(element); Thread.sleep(200); box(element) == last }
        }
        throw AssertionError("$element does not come into sight: it is at $last in ${box(within)}, a finger moved nothing $stays times, and this lies there: ${phone.js(BELOW_THE_FINGER)}")
    }

    private companion object {
        const val BELOW_THE_FINGER = "[...document.querySelectorAll('#menu .parts')].map((parts) => { const { left, top, width, height } = parts.getBoundingClientRect(); return [parts.scrollTop, parts.scrollHeight, height, ...[0.25, 0.5, 0.75].map((part) => document.elementFromPoint(left + width / 2, top + height * part)?.outerHTML.slice(0, 120))].join(' ') }).join()"
    }

    /** How far the finger moves so that something of this size, at this place of a room, comes into it. */
    private fun way(from: Double, size: Double, room: Double) = when {
        from < -1 -> room / 2
        from + size > room + 1 && size < room -> -room / 2
        else -> 0.0
    }

    /** All buttons that are in the row under the file now. Those for a pen or for letters to many people only come at times. */
    fun tools() = (phone.js("[...document.querySelectorAll('#toolbar [data-tool]:not([hidden])')].map(({ dataset }) => dataset.tool)") as JSONArray)
        .let { names -> List(names.length(), names::getString).toSet() }

    // ---- menus ----

    /** Those of a document. */
    val menus = listOf("file", "home", "insert", "draw", "design", "layout", "references", "mailings", "review", "view")
    val sheetMenus = listOf("file", "home", "insert", "pageLayout", "formulas", "data", "review", "view")
    val slideMenus = listOf("file", "home", "insert", "design", "transitions", "animations", "slideShow", "review", "view")

    /** Opens a menu and uses parts of it, each in the list or on the page of the one before. */
    fun menu(id: String, vararg parts: String) {
        if (phone.js("document.getElementById('menu').hidden") == true) tool("menu")
        press("#menu [data-menu=$id]", within = "#menu [role=tablist]")
        parts.forEach(::part)
    }

    fun closeMenu() {
        phone.tap("#menu .head > .icon-button:last-child")
        phone.untilDone("the menu is closed") { phone.js("document.getElementById('menu').hidden") }
        phone.untilQuiet()
    }

    fun part(id: String) = press("#menu [data-tool=$id]", within = "#menu .parts")

    /** Moves the menu until its last part is in sight. A piece without parts, like the times of a show that has none, takes no room. */
    fun toItsEnd() = reach("#menu .parts > :not(.piece):not(:has(~ :not(.piece)))", within = "#menu .parts")

    /** Writes into a line of the menu. */
    fun writeIn(id: String, text: String) {
        reach("#menu [data-tool=$id]", within = "#menu .parts")
        phone.tap("#menu [data-tool=$id] :is(input, textarea)")
        phone.untilKeyboard()
        phone.write(text)
        phone.untilDone("$text is in $id") { phone.js("document.querySelector('#menu [data-tool=$id] :is(input, textarea)').value") == text }
    }

    // ---- content ----

    /** All text of the document or of the open title, or what is in the chosen cell. */
    fun text(): String {
        Thread.sleep(500)
        phone.untilQuiet() // the last letter
        return phone.js("""(() => {
            if (location.search.includes('type=cell')) return document.getElementById('formula').value;
            const { editor } = window.Asc;
            editor.asc_EditSelectAll();
            return editor.asc_GetSelectedText().trim();
        })()""") as String
    }

    fun save() {
        phone.tap("#save")
        phone.until("the file is saved") { phone.js("document.getElementById('file').dataset.status") == "saved" }
    }
}
