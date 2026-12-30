package app.daftar.office

import org.json.JSONArray
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test

/** The person has chosen the largest letters in Android's settings. */
class LargeLettersTest {
    @get:Rule val phone = Phone(letters = 2f)
    private val editor = Editor(phone)

    @Test fun everyTextStillHasItsPlace() {
        look("the first page")
        for (type in listOf("word", "cell", "slide")) {
            editor.startNew(type)
            look(type)
            editor.start(type)
            phone.write("नमस्ते")
            editor.tool("size") // its choices are on a strip of their own
            look("the sizes for letters in $type")
            phone.tap("#file")
            phone.until("the sheet with the name") { phone.js("document.querySelector('dialog[open]') !== null") }
            look("the sheet with the name of $type")
            phone.tap(".choices button") // saves a copy, so nothing is asked on the way back
            phone.until("the copy is saved") { phone.js("document.getElementById('file').dataset.status") == "saved" }
            phone.tap("#back")
            phone.untilHome()
        }
    }

    @Test fun theMenusHavePlaceToo() {
        editor.startNew("word")
        editor.tapText()
        phone.write("नमस्ते")
        lookAt(editor.menus)
    }

    @Test fun theMenusOfASheetHavePlaceToo() {
        editor.startNew("cell")
        lookAt(editor.sheetMenus)
    }

    @Test fun theMenusOfAPresentationHavePlaceToo() {
        editor.startNew("slide")
        lookAt(editor.slideMenus)
    }

    private fun lookAt(menus: List<String>) = menus.forEach { id ->
        editor.menu(id)
        look("the menu $id")
        editor.toItsEnd()
        look("the end of the menu $id")
    }

    private fun look(where: String) {
        val height = phone.js(HEIGHT) as Number
        phone.tell("$where: a line of letters of 100 px is $height px high")
        phone.picture("large letters, $where")
        assertTrue("letters are twice as large on $where, not only $height px", height.toDouble() > 200)
        val tight = phone.js(phone.sample("too-tight.js").decodeToString()) as JSONArray
        assertEquals(where, "[]", "$tight")
    }

    private companion object {
        const val HEIGHT = """(() => {
            const line = document.body.appendChild(document.createElement('div'));
            line.style.cssText = 'position: absolute; font: 100px/1.2 sans-serif';
            line.textContent = 'क';
            const { height } = line.getBoundingClientRect();
            line.remove();
            return height;
        })()"""
    }
}
