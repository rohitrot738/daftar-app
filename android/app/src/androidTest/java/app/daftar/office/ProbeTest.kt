package app.daftar.office

import org.junit.Rule
import org.junit.Test

/** Finds out why a finger on some rows does not move a menu. Goes away when that is known. */
class ProbeTest {
    @get:Rule val phone = Phone(letters = 2f)
    private val editor = Editor(phone)

    private fun moves(row: Int, up: Double, name: String) {
        val (y, about) = (phone.js("window.probePut($row, $up)") as String).split("|", limit = 2)
        Thread.sleep(300)
        val before = phone.js("(window.probe.length = 0, document.querySelector('#menu .parts').scrollTop)") as Number
        phone.drag(206.0, y.toDouble(), 0.0, -150.0)
        Thread.sleep(400)
        val after = phone.js("document.querySelector('#menu .parts').scrollTop") as Number
        val isMoved = after.toDouble() - before.toDouble() > 50
        phone.tell("PROBE $name | row $row up $up y $y $about: ${if (isMoved) "moves" else "STAYS"} ${phone.js("window.probe.join(', ')")}")
    }

    private fun look(name: String, style: String = "", first: String = "", then: String = "") {
        editor.startNew("slide")
        phone.js("(() => { $first; document.head.append(Object.assign(document.createElement('style'), { id: 'probeStyle', textContent: '#menu .parts .tools { $style }' })); })()")
        editor.menu("home")
        Thread.sleep(500)
        phone.js("""(() => {
            window.probe = [];
            for (const type of ['touchstart', 'touchend', 'touchcancel', 'pointerdown', 'pointercancel', 'scroll'])
                window.addEventListener(type, (event) => window.probe.push([type, event.cancelable, event.target.className || event.target.nodeName].join(' ')), { capture: true, passive: true });
            const parts = document.querySelector('#menu .parts');
            window.probePut = (row, up) => {
                const element = parts.querySelectorAll('.tools')[row], down = element.getBoundingClientRect().height - up;
                parts.scrollTop += element.getBoundingClientRect().top + down - 620;
                const y = element.getBoundingClientRect().top + down, hit = document.elementFromPoint(206, y), style = getComputedStyle(element);
                return y + '|' + [element.dataset.more, hit?.nodeName, style.touchAction, style.overflowX, style.overflowY].join(' ');
            };
            $then;
        })()""")
        Thread.sleep(500)
        for (row in listOf(4, 6)) for (up in listOf(0.4, 1.0, 1.6, 2.4, 4.0, 26.0)) moves(row, up, name)
        moves(4, 1.0, "$name again")
    }

    @Test fun asItIs() = look("as it is")
    @Test fun manipulation() = look("manipulation", "touch-action: manipulation")
    @Test fun hiddenDown() = look("hidden down", "overflow-y: hidden")
    @Test fun contain() = look("contain", "overscroll-behavior-x: contain")
    @Test fun toggled() = look("hidden and back", then = "const own = document.getElementById('probeStyle'); own.textContent = '#menu .parts .tools { overflow: hidden }'; parts.offsetHeight; requestAnimationFrame(() => requestAnimationFrame(() => own.remove()))")
    @Test fun withoutListeners() = look("without its listeners", then = "document.querySelectorAll('#menu .parts .tools').forEach((row) => { row.onpointerdown = row.oncontextmenu = row.onclick = row.onpointercancel = null; })")
    @Test fun withoutContextMenu() = look("without its context menu", then = "document.querySelectorAll('#menu .parts .tools').forEach((row) => { row.oncontextmenu = null; })")
    @Test fun withoutPointerDown() = look("without pointerdown", then = "document.querySelectorAll('#menu .parts .tools').forEach((row) => { row.onpointerdown = null; })")
    @Test fun noMask() = look("no mask", "-webkit-mask: none !important; mask: none !important")
}
