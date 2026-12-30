package app.daftar.office

import org.junit.Rule
import org.junit.Test

/** Finds out what takes a slide away from the finger that carries it. Goes away when that is known. */
class ProbeTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    private class Way(val name: String, val change: String = "", val stay: Long = 800)

    @Test fun whatEndsATouch() {
        editor.startNew("slide")
        editor.tool("addSlide")
        editor.tool("addSlide")
        phone.js("""(() => {
            window.probe = [];
            for (const type of ['touchstart', 'touchmove', 'touchend', 'touchcancel', 'pointercancel', 'contextmenu', 'dragstart', 'blur', 'focusin', 'selectstart', 'selectionchange'])
                window.addEventListener(type, (event) => window.probe.push([Math.round(performance.now()), type, 'of', Math.round(event.timeStamp), event.cancelable, event.defaultPrevented, event.target?.nodeName].join(' ')), { passive: true });
            document.addEventListener('scroll', ({ target }) => window.probe.push(Math.round(performance.now()) + ' scroll ' + target.className), true);
        })()""")
        for (way in listOf(
            Way("as it is"),
            Way("the finger rests longer", stay = 2000),
            Way("no trembling of the phone", "Object.defineProperty(navigator, 'vibrate', { value: () => true, configurable: true })"),
            Way("the slide keeps its events", "document.head.insertAdjacentHTML('beforeend', '<style class=probe>.sorter .slide.lifted { pointer-events: auto !important; }</style>')"),
            Way("the menu of the page may come", "window.addEventListener('contextmenu', (event) => event.stopImmediatePropagation(), true)"),
            Way("nothing goes to another place by touch", "document.styleSheets[0].insertRule('.sorter .slide { touch-action: none !important; }', document.styleSheets[0].cssRules.length)"),
        )) {
            phone.js("(() => { ${way.change}; })()")
            editor.menu("view", "slidesSmall")
            phone.untilDone("the pictures are there") { phone.js("document.querySelectorAll('.sorter .slide img[src]').length") == 3 }
            phone.untilQuiet()
            phone.js("window.probe.length = 0")
            phone.shell("logcat -c")
            val (x, y, toX, toY) = (phone.js("""(() => {
                const middle = (i) => { const { x, y, width, height } = document.querySelector(`.sorter [data-slide="${'$'}{i}"]`).getBoundingClientRect(); return [x + width / 2, y + height / 2]; };
                return [...middle(2), ...middle(0)].join(' ');
            })()""") as String).split(" ").map(String::toDouble)
            phone.carry(x, y, toX - 40, toY, way.stay)
            Thread.sleep(1500)
            phone.tell("PROBE ${way.name}\n" + phone.js("window.probe.join('\\n')"))
            phone.tell(phone.shell("logcat -d -v time").lines().filter { Regex("Input|cr_|chromium|Drag|ibrat|ViewRoot|Gesture|LongPress|ActionMode").containsMatchIn(it) }.takeLast(30).joinToString("\n") { it.take(220) })
            phone.shell("input keyevent BACK")
            phone.untilDone("the small slides are away") { phone.js("document.querySelector('.sorter') === null") }
        }
    }
}
