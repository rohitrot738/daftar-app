// The list of the slides: below the open slide, or beside it when the phone lies on its side.
// While the keyboard is open the list is away, for the slide needs the room.
const KEYBOARD = 100; // px. Nothing else makes the page so much lower, not even a panel.

/** Keeps `list` in the state: whether the list can be seen. */
export function createSlideList(holder, engine, state) {
  let isWanted = true, place;
  let width, height; // the room without the keyboard

  function update() {
    if (holder.clientWidth !== width) height = 0;
    width = holder.clientWidth;
    height = Math.max(height, holder.clientHeight);
    const list = isWanted && holder.clientHeight > height - KEYBOARD;
    const next = !list ? null : screen.width > screen.height ? 'beside' : 'below';
    if (next !== place) engine.showSlides(place = next);
    state.set({ list });
  }

  function toggle() {
    isWanted = !state.now.list;
    if (isWanted) {
      engine.leaveText();
      height = 0;
    }
    update();
  }

  update();
  new ResizeObserver(update).observe(holder);
  return { toggle };
}
