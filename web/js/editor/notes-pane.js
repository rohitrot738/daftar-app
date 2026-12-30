// The notes of the open slide, below it. The engine draws them and lets the keyboard write there; here is their height, and what a finger needs.
const PART = 0.35, LEAST = 90; // of the room, and px

/** Keeps `notes` in the state: whether they can be seen. @returns {{isShown: boolean, show: (isShown: boolean) => void}} */
export function createNotesPane(holder, engine, state) {
  let isWanted = false, height = 0;
  function update() {
    const next = isWanted && !state.now.isMaster ? Math.max(LEAST, Math.round(holder.clientHeight * PART)) : 0;
    if (next === height) return;
    engine.showNotes(height = next);
    state.set({ notes: height > 0 });
  }
  new ResizeObserver(update).observe(holder);
  state.onChange(update);

  const inside = ({ target }) => target.closest?.('#id_panel_notes');
  let last = 0;
  holder.addEventListener('touchstart', (event) => { if (inside(event)) last = event.touches[0].clientY; }, { passive: true });
  holder.addEventListener('touchmove', (event) => {
    if (!inside(event)) return;
    const { clientY } = event.touches[0];
    engine.scrollNotes(last - clientY);
    last = clientY;
  }, { passive: true });
  holder.addEventListener('click', (event) => { if (inside(event)) engine.focusText(); });

  return {
    get isShown() { return height > 0; },
    show(isShown) {
      isWanted = isShown;
      update();
    },
  };
}
