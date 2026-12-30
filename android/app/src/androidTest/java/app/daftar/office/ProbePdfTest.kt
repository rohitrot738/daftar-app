package app.daftar.office

import android.content.Intent
import org.json.JSONArray
import org.junit.Rule
import org.junit.Test

/** Finds out why a finger that rests on a PDF chooses no word. Goes away when that is known. */
class ProbePdfTest {
    @get:Rule val phone = Phone()

    @Test fun whatAFingerThatRestsChooses() {
        phone.pass("रिपोर्ट.pdf", phone.sample("pages.pdf"), "application/pdf", Intent.ACTION_VIEW)
        phone.untilOpen()
        phone.js("""(() => {
            window.probe = [];
            const note = (...what) => window.probe.push([Math.round(performance.now()), ...what].join(' '));
            const state = () => JSON.stringify([window.Daftar.chosenInPdf(window.Asc.editor), window.Asc.editor.asc_GetSelectedText(), document.querySelector('.popup')?.hidden]);
            const choose = window.Daftar.choosePdfWord;
            window.Daftar.choosePdfWord = (api, x, y) => { const answer = choose(api, x, y); note('choosePdfWord', x, y, state()); return answer; };
            for (const type of ['pointerdown', 'pointerup', 'pointercancel', 'touchstart', 'touchend', 'touchcancel', 'contextmenu', 'blur', 'focusin', 'mousedown', 'mouseup', 'click'])
                window.addEventListener(type, (event) => { note(type, event.isPrimary, event.target.id || event.target.nodeName); setTimeout(() => note('after', type, state())); }, true);
            window.probeState = state;
        })()""")
        for ((wait, down) in listOf(0L to 0.218, 1000L to 0.218, 3000L to 0.218, 5000L to 0.218, 0L to 0.20, 0L to 0.21, 0L to 0.226, 0L to 0.235, 0L to 0.12)) {
            Thread.sleep(wait)
            phone.js("window.probe.length = 0")
            val at = phone.js("(({ x, y, width }) => [x + width * .24, y + 8 + width * $down])(document.getElementById('holder').getBoundingClientRect())") as JSONArray
            phone.hold(at.getDouble(0), at.getDouble(1))
            Thread.sleep(1500)
            phone.tell("PROBE $wait $down " + phone.js("window.probe.join('\\n') + '\\n' + window.probeState()"))
        }
    }
}
