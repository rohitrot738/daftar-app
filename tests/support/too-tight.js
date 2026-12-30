// What has too little room on the page: texts larger than their place, and what reaches out of its row or of the screen. Rows
// may scroll, names may end in "…", and of what a person has written into a field one whole line is enough. A screen of
// 411.4 px says that it has 411. An expression, for the browser's tests and for those on Android alike.
[...document.querySelectorAll('header *, nav *, main *, dialog *, #formula-row *, #tabs *, .tools *')].filter((element) => {
  if (!element.checkVisibility({ visibilityProperty: true }) || element.closest('svg')) return false;
  const box = element.getBoundingClientRect(), row = element.closest('header, #formula-row, #tabs, .tools');
  const isInRowThatScrolls = Boolean(row?.matches('#tabs, .tools'));
  const isOut = (!isInRowThatScrolls && (box.left < 0 || box.right > screen.width + 1)) ||
    (row !== null && (box.top < row.getBoundingClientRect().top - 1 || box.bottom > row.getBoundingClientRect().bottom + 1));
  const hasText = element.matches('textarea') || [...element.childNodes].some((node) => node.nodeType === Node.TEXT_NODE && node.data.trim());
  const isWider = element.clientWidth > 0 && element.scrollWidth > element.clientWidth + 1 && getComputedStyle(element).textOverflow !== 'ellipsis';
  const { lineHeight, paddingTop, paddingBottom } = getComputedStyle(element);
  const height = element.matches('textarea') && element.value ? parseFloat(lineHeight) + parseFloat(paddingTop) + parseFloat(paddingBottom) : element.scrollHeight;
  const isHigher = element.matches('textarea, .tab, .tool') && height > element.clientHeight;
  return isOut || (hasText && (isWider || isHigher));
}).map((element) => `${element.id || element.className || element.tagName}: ${(element.ariaLabel || element.textContent || element.placeholder || '').trim().slice(0, 30)} (${[element.getBoundingClientRect().left, element.getBoundingClientRect().right, screen.width, element.scrollWidth, element.clientWidth].join(' ')})`)
