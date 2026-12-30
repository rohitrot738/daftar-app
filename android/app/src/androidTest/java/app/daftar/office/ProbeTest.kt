package app.daftar.office

import org.junit.Rule
import org.junit.Test

/** Finds out why a finger on some rows does not move a menu. Goes away when that is known. */
class ProbeTest {
    @get:Rule val phone = Phone(letters = 2f)
    private val editor = Editor(phone)

    private fun moves(row: Int, up: Double, name: String, across: Double) {
        val (y, about) = (phone.js("window.probePut($row, $up)") as String).split("|", limit = 2)
        Thread.sleep(300)
        val before = phone.js("(window.probe.length = 0, window.probeAt($row))") as Number
        phone.drag(206.0, y.toDouble(), across, if (across == 0.0) -150.0 else 0.0)
        Thread.sleep(400)
        val after = phone.js("window.probeAt($row)") as Number
        val isMoved = after.toDouble() - before.toDouble() > 50
        phone.tell("PROBE $name | row $row up $up y $y $about: ${if (isMoved) "moves" else "STAYS"} ${phone.js("window.probe.join(', ')")}")
    }

    private fun look(name: String, style: String = "", first: String = "", then: String = "", ups: List<Double> = listOf(0.4, 1.0, 1.6, 2.4, 3.2), across: Double = 0.0) {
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
            window.probeAt = (row) => parts.scrollTop + parts.querySelectorAll('.tools')[row].scrollLeft;
            $then;
        })()""")
        Thread.sleep(500)
        for (row in listOf(4, 6)) for (up in ups) moves(row, up, name, across)
    }

    @Test fun widePadding() = look("wide padding", "padding-bottom: 20px", ups = listOf(1.0, 2.4, 4.0, 6.0, 9.0, 14.0, 19.0))
    @Test fun buttonsAllOver() = look("buttons all over", "padding-block: 0 } #menu .parts .tool { border-block: 2px solid transparent; background-clip: padding-box; min-height: 52px", ups = listOf(0.4, 1.0, 1.6, 2.4, 3.2))
    @Test fun olderWay() = look("older way of no scrollbar", "scrollbar-width: auto } #menu .parts .tools::-webkit-scrollbar { display: none")
    @Test fun withScrollbar() = look("with a scrollbar", "scrollbar-width: auto")
    @Test fun notHit() = look("only its buttons are hit", "pointer-events: none } #menu .parts .tools > * { pointer-events: auto")
    @Test fun sideways() = look("sideways", ups = listOf(1.0, 2.0, 10.0), across = -150.0)
    @Test fun buttonsNotHit() = look("the buttons are not hit", "} #menu .parts .tools > * { pointer-events: none", ups = listOf(1.0, 10.0, 26.0, 40.0))
    @Test fun hiddenBoth() = look("nothing to scroll in it", "overflow: hidden")
}
