// One row of buttons. What a tool is stands in toolbar.js.
import { t } from '../strings.js';
import { icon, make, toast } from '../ui.js';
import { isOff } from './lock.js';

const HOLD = 500; // ms, for a long press

export const nameOf = (tool) => tool.name ?? t(`tool.${tool.id}`);

/** The outline of a shape. ends: how many of its ends have an arrow */
function drawn({ path, ends }) {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  const add = (parent, tag, attributes) => {
    const element = document.createElementNS('http://www.w3.org/2000/svg', tag);
    for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, value);
    parent.append(element);
    return element;
  };
  svg.setAttribute('class', 'outline');
  if (ends) add(add(svg, 'marker', { id: 'arrow', orient: 'auto-start-reverse', refX: 3, refY: 3, markerWidth: 6, markerHeight: 6 }), 'path', { d: 'M0 0L4 3L0 6' });
  add(svg, 'path', { d: path, ...(ends && { 'marker-end': 'url(#arrow)' }), ...(ends === 2 && { 'marker-start': 'url(#arrow)' }) });
  return svg;
}

/**
 * @param {HTMLElement} row  it scrolls when it is longer than the screen
 * @param {(tool: object) => void} tap
 * @param {(tool: object) => string|null} [expanded]  for a tool that opens something: is that open?
 */
export function createRow(row, state, tap, expanded = () => null) {
  let shown = [], hidesSome = false; // [tool, button], and whether one of them is not always there

  // A tap must not take the keyboard away from the file.
  row.onmousedown = (event) => event.preventDefault();

  // A long press says what a button is for, and does nothing else. A busy phone tells late that the finger has gone, but
  // the events know their own time.
  let timer, held = false;
  row.onpointerdown = (down) => {
    held = false;
    clearTimeout(timer);
    const [tool] = shown.find(([, button]) => button.contains(down.target)) ?? [];
    if (!tool) return;
    const tell = () => toast(nameOf(tool));
    timer = setTimeout(tell, HOLD);
    row.onpointerup = (up) => {
      clearTimeout(timer);
      held = up.timeStamp - down.timeStamp >= HOLD;
      if (held) tell();
    };
  };
  row.onpointercancel = () => clearTimeout(timer); // the row scrolls
  row.oncontextmenu = (event) => event.preventDefault();
  const more = () => { row.dataset.more = row.scrollLeft + row.clientWidth < row.scrollWidth - 4; };
  row.onscroll = more;
  new ResizeObserver(more).observe(row);

  // Some pictures take a while to be made. They are made one after the other when the person sees their place.
  const waiting = new Map(); // element -> function that gives its address
  const seen = new IntersectionObserver(async (entries) => {
    for (const { isIntersecting, target } of entries) {
      const address = isIntersecting && waiting.get(target);
      if (!address) continue;
      waiting.delete(target);
      seen.unobserve(target);
      target.src = await address();
      await new Promise(requestAnimationFrame);
    }
  });
  function picture(image) {
    const element = make('img', { alt: '' });
    if (typeof image === 'function') {
      waiting.set(element, image);
      seen.observe(element);
    } else element.src = image;
    return element;
  }

  function create(tool) {
    const button = make('button', { className: tool.swatch ? 'tool swatch' : 'tool', onclick: () => held || tap(tool) });
    button.dataset.tool = tool.id;
    if (tool.wide) button.append(icon(tool.icon), nameOf(tool));
    else button.ariaLabel = nameOf(tool);
    if (tool.outline) button.append(drawn(tool.outline()));
    if (tool.image) button.append(picture(tool.image));
    if (tool.caption) button.append(make('small', { textContent: nameOf(tool) }));
    if (tool.draws) button.append(tool.draws());
    shown.push([tool, button]);
    return button;
  }

  /** A line stands only between buttons that are there. */
  function divide() {
    let line = null, isAfterButton = false;
    for (const one of row.children) {
      if (one.className === 'divider') {
        one.hidden = true;
        if (isAfterButton) line = one;
      } else if (!one.hidden) {
        if (line) line.hidden = false;
        line = null;
        isAfterButton = true;
      }
    }
  }

  return {
    fill(groups) {
      shown = [];
      row.replaceChildren(...groups.flatMap((group, i) => [...(i ? [make('span', { className: 'divider' })] : []), ...group.map(create)]));
      hidesSome = groups.flat().some(({ isShown }) => isShown);
      row.scrollLeft = 0;
      more();
    },
    update() {
      const { now } = state, value = (part) => (typeof part === 'function' ? part(now) : part);
      for (const [tool, button] of shown) {
        if (tool.isOn) button.ariaPressed = String(Boolean(tool.isOn(now)));
        button.ariaDisabled = String(isOff(tool, now));
        if (tool.isShown) button.hidden = !tool.isShown(now);
        button.ariaExpanded = expanded(tool);
        if (tool.wide || tool.outline || tool.image || tool.draws) continue;
        if (tool.colour) button.style.setProperty('--now', value(tool.colour) ?? 'currentColor');
        const look = value(tool.icon ?? tool.text ?? tool.swatch);
        if (button.dataset.look === look) continue;
        button.dataset.look = look;
        if (tool.icon) button.replaceChildren(icon(look));
        else if (tool.text) button.textContent = look;
        else button.style.setProperty('--swatch', look);
      }
      if (hidesSome) divide();
    },
  };
}
