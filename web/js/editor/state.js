// What the buttons show about the place in the file where the person is.

/** @returns {{now: object, set(values: object): void, onChange(fn: (now: object) => void): void}} */
export function createState(now = {}) {
  const listeners = [];
  let waiting = false;
  return {
    now,
    /** The engine reports one thing after the other; the listeners run once for all of them. */
    set(values) {
      Object.assign(now, values);
      if (waiting) return;
      waiting = true;
      queueMicrotask(() => {
        waiting = false;
        for (const fn of listeners) fn(now);
      });
    },
    onChange: (fn) => listeners.push(fn),
  };
}
