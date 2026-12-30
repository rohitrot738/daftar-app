package app.daftar.office

import org.junit.Rule
import org.junit.Test

/** Finds out why a finger on some rows does not move a menu. Goes away when that is known. */
class ProbeTest {
    @get:Rule val phone = Phone(letters = 2f)
    private val editor = Editor(phone)

    private fun moves(row: Int, at: String, name: String): Boolean {
        val (y, about) = (phone.js("window.probePut($row, '$at')") as String).split("|", limit = 2)
        Thread.sleep(300)
        val before = phone.js("(window.probe.length = 0, document.querySelector('#menu .parts').scrollTop)") as Number
        phone.drag(206.0, y.toDouble(), 0.0, -150.0)
        Thread.sleep(400)
        val after = phone.js("document.querySelector('#menu .parts').scrollTop") as Number
        val isMoved = after.toDouble() - before.toDouble() > 50
        phone.tell("PROBE $name row $row $at y $y $about: ${if (isMoved) "moves" else "STAYS $before " + phone.js("window.probe.join(', ')")}")
        return isMoved
    }

    @Test fun whatKeepsAMenuFromMoving() {
        editor.startNew("slide")
        editor.menu("home")
        phone.js("""(() => {
            window.probe = [];
            for (const type of ['touchstart', 'touchmove', 'touchend', 'touchcancel', 'pointercancel', 'scroll'])
                window.addEventListener(type, (event) => { const line = [type, event.cancelable, event.target.className || event.target.nodeName, event.target.scrollTop]; setTimeout(() => window.probe.push([...line, event.defaultPrevented].join(' '))); }, { capture: true, passive: true });
            const parts = document.querySelector('#menu .parts');
            window.probePut = (row, at) => {
                const element = parts.querySelectorAll('.tools')[row], down = at === 'top' ? 1 : at === 'middle' ? element.offsetHeight / 2 : element.offsetHeight - 1;
                parts.scrollTop += element.getBoundingClientRect().top + down - 620;
                const y = element.getBoundingClientRect().top + down, hit = document.elementFromPoint(206, y), style = getComputedStyle(element);
                return y + '|' + [element.ariaLabel, 'more', element.dataset.more, 'on', hit?.nodeName, hit?.className, hit?.dataset?.tool, 'heights', element.scrollHeight, element.clientHeight, element.getBoundingClientRect().height, 'widths', element.scrollWidth, element.clientWidth, style.touchAction, style.overflowY, 'rest', parts.scrollHeight - parts.clientHeight - parts.scrollTop].join(' ');
            };
        })()""")
        val rows = (phone.js("document.querySelectorAll('#menu .parts .tools').length") as Number).toInt()
        val stuck = (0 until rows).flatMap { row -> listOf("top", "middle", "bottom").filter { !moves(row, it, "as it is") }.map { row to it } }
        for ((name, change) in listOf(
            "no mask" to "-webkit-mask: none !important; mask: none !important",
            "nothing to scroll in it" to "overflow: hidden !important",
            "clipped" to "overflow-y: clip !important; overflow-x: clip !important",
            "hidden down" to "overflow-y: hidden !important",
            "touch-action" to "touch-action: pan-x pan-y !important",
            "contain" to "overscroll-behavior-x: contain !important",
        )) {
            phone.js("(() => { document.getElementById('probeStyle')?.remove(); document.head.append(Object.assign(document.createElement('style'), { id: 'probeStyle', textContent: '#menu .parts .tools { $change }' })); })()")
            for ((row, at) in stuck.take(4)) moves(row, at, name)
        }
        phone.js("document.getElementById('probeStyle')?.remove()")
        phone.js("document.querySelectorAll('#menu .parts .tools').forEach((row) => { row.onpointerdown = row.oncontextmenu = row.onclick = null; })")
        for ((row, at) in stuck.take(4)) moves(row, at, "without its listeners")
    }
}

class ProbeCarryTest {
    @get:Rule val phone = Phone()
    private val editor = Editor(phone)

    @Test fun whereACarriedSlideGoes() {
        editor.startNew("slide")
        editor.doubleTapTitle()
        phone.write("पहली")
        for (title in listOf("दूसरी", "तीसरी")) {
            editor.tool("addSlide")
            editor.doubleTapTitle()
            phone.write(title)
        }
        phone.js("""(() => {
            window.probe = [];
            const move = window.Daftar.moveSlides;
            window.Daftar.moveSlides = (api, ...more) => { window.probe.push('moveSlides ' + JSON.stringify(more)); try { return move(api, ...more); } catch (error) { window.probe.push(String(error.stack)); throw error; } };
            window.addEventListener('error', ({ message }) => window.probe.push(message));
            for (const type of ['touchstart', 'touchmove', 'touchend', 'touchcancel'])
                window.addEventListener(type, ({ changedTouches: [{ clientX, clientY }] }) => window.probe.push([type, Math.round(clientX), Math.round(clientY), document.querySelector('.lifted') ? 'lifted' : '', ...document.elementsFromPoint(clientX, clientY).map((one) => one.dataset?.slide ?? one.nodeName)].join(' ')), { capture: true, passive: true });
            window.probeSlides = () => JSON.stringify(window.Daftar.slides(window.Asc.editor).map(({ title, isChosen }) => [title, isChosen]));
        })()""")
        phone.tell("PROBE before " + phone.js("window.probeSlides()"))
        for (turn in 1..2) {
            editor.menu("view", "slidesSmall")
            phone.untilDone("the pictures are there") { phone.js("document.querySelectorAll('.sorter .slide img[src]').length") == 3 }
            phone.untilQuiet()
            val (x, y, toX, toY) = (phone.js("""(() => {
                const middle = (i) => { const { x, y, width, height } = document.querySelector(`.sorter [data-slide="${'$'}{i}"]`).getBoundingClientRect(); return [x + width / 2, y + height / 2]; };
                return [...middle(2), ...middle(0)].join(' ');
            })()""") as String).split(" ").map(String::toDouble)
            phone.js("window.probe.length = 0")
            phone.carry(x, y, toX - 40, toY)
            Thread.sleep(2000)
            phone.tell("PROBE after " + phone.js("window.probeSlides() + '\\n' + window.probe.join('\\n')"))
            phone.shell("input keyevent BACK")
            phone.untilDone("the small slides are away") { phone.js("document.querySelector('.sorter') === null") }
        }
    }
}
