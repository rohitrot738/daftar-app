// Runs before the first paint, so that the page opens in the colour of its kind of file.
document.documentElement.dataset.type = new URLSearchParams(location.search).get('type');
