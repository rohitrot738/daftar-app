package app.daftar.office

import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Rule
import org.junit.Test

/** The menus of a presentation on a phone. The browser tests look at each part of them more closely. */
class SlideMenusTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Before fun openASlideWithATitle() {
        editor.startNew("slide")
        editor.doubleTapTitle()
        phone.write("पहली")
    }

    private fun saved(): OfficeFile {
        editor.save()
        return OfficeFile(phone.read(phone.made.single()))
    }
    private fun nextSlide(title: String) {
        editor.tool("addSlide")
        editor.doubleTapTitle()
        phone.write(title)
    }
    private fun OfficeFile.slides() = names.filter { Regex("ppt/slides/slide\\d+\\.xml").matches(it) }

    /** Where the middle of an element is on the page. */
    private fun middleOf(selector: String): Pair<Double, Double> {
        val place = phone.js("(() => { const { x, y, width, height } = document.querySelector('$selector').getBoundingClientRect(); return `\${x + width / 2} \${y + height / 2}`; })()") as String
        return place.split(" ").map(String::toDouble).let { (x, y) -> x to y }
    }

    @Test fun aFingerReachesEveryMenuAndItsEnd() {
        for (id in editor.slideMenus) {
            editor.menu(id)
            phone.picture("the menu $id of a presentation")
            editor.toItsEnd()
            phone.picture("the end of the menu $id of a presentation")
        }
        phone.shell("input keyevent BACK")
        phone.untilDone("the menu is closed") { phone.js("document.getElementById('menu').hidden") }
    }

    @Test fun aThemeATransitionAndAnEffectAreShown() {
        for ((menu, parts) in listOf(
            "design" to listOf("design", "design-leaf"), "transitions" to listOf("transition", "transition-push"),
            "animations" to listOf("drawingsList", "drawing-1"), "animations" to listOf("effect", "effect-come", "effect-come-fly"),
        )) {
            editor.menu(menu, *parts.toTypedArray())
            editor.closeMenu()
        }
        phone.picture("a slide with a theme and an effect")
        editor.tool("show")
        phone.until("the show") { phone.js("document.getElementById('show') !== null") }
        Thread.sleep(2000)
        phone.tapScreen(600f, 600f) // the title flies in
        Thread.sleep(1500)
        phone.picture("the title has come with its effect")
        phone.shell("input keyevent BACK")
        phone.until("the show is over") { phone.js("document.getElementById('show') === null") }
        val file = saved()
        val slide = file.xml(file.slides().single())
        assertTrue(slide, "<p:transition" in slide && "presetClass=\"entr\"" in slide)
    }

    @Test fun notesAreWrittenBelowTheSlide() {
        editor.menu("view", "notesPane")
        editor.closeMenu()
        val (x, y) = middleOf("#id_panel_notes")
        phone.tap(x, y - 25)
        phone.untilKeyboard()
        phone.write("यह धीरे बोलना है")
        phone.picture("notes below the slide")
        val file = saved()
        assertTrue(file.names.filter { it.startsWith("ppt/notesSlides/notesSlide") }.any { "यह धीरे बोलना है" in file.text(it) })
    }

    @Test fun aSlideIsCarriedToAnotherPlace() {
        nextSlide("दूसरी")
        nextSlide("तीसरी")
        editor.menu("view", "slidesSmall")
        phone.untilDone("the pictures are there") { phone.js("document.querySelectorAll('.sorter .slide img[src]').length") == 3 }
        phone.untilQuiet()
        phone.picture("all slides small")
        val (x, y) = middleOf(".sorter [data-slide=\"2\"]")
        val (toX, toY) = middleOf(".sorter [data-slide=\"0\"]")
        phone.carry(x, y, toX - 40, toY)
        phone.untilDone("the slide is at its new place") { phone.js("window.Daftar.slides(window.Asc.editor)[0].title") == "तीसरी" }
        phone.picture("a slide has been carried to the front")
        phone.shell("input keyevent BACK")
        phone.untilDone("the small slides are away") { phone.js("document.querySelector('.sorter') === null") }
        val file = saved()
        assertEquals(listOf("तीसरी", "पहली", "दूसरी"), file.slides().map(file::text))
    }

    @Test fun theMasterIsOpenedAndClosed() {
        editor.menu("view", "viewMaster")
        editor.menu("master", "layoutNew")
        phone.picture("a new layout and the menu of the master")
        editor.closeMenu()
        phone.picture("a new layout")
        editor.menu("master", "masterClose")
        phone.untilDone("the slides are back") { phone.js("window.Daftar.isMaster(window.Asc.editor)") == false }
        assertEquals("पहली", editor.text())
    }
}
