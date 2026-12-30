// A day, written as a form wants it: dd/mm/yyyy, d-mmm-yy and the like.
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

/** @returns {string} empty: the pattern wants something else than day, month and year */
export function fromDay(date, pattern) {
  const day = date.getDate(), month = date.getMonth(), year = date.getFullYear(), two = (number) => String(number).padStart(2, '0');
  const parts = { d: String(day), dd: two(day), m: String(month + 1), mm: two(month + 1), mmm: MONTHS[month].slice(0, 3), mmmm: MONTHS[month], yy: two(year % 100), yyyy: String(year) };
  const words = pattern.match(/[A-Za-z]+/g) ?? [];
  return words.length && words.every((word) => word in parts) ? pattern.replace(/[A-Za-z]+/g, (word) => parts[word]) : '';
}
