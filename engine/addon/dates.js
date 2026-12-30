// The engine has no Hindi names for the months and the days, and writes English ones into dates that ask for Hindi.
// Compiled together with the engine.
(function () {
	const HINDI = 1081, INDIA = 16393;
	const names = (count, date, options) => Array.from({length: count}, (_, i) => new Intl.DateTimeFormat("hi-IN", options).format(date(i)));
	const month = (i) => new Date(2023, i, 15), day = (i) => new Date(2023, 0, 1 + i); // the first of January was a Sunday
	const all = AscCommon.g_aCultureInfos;
	if (!all[HINDI]) {
		all[HINDI] = Object.assign({}, all[INDIA], {
			LCID: HINDI,
			Name: "hi-IN",
			DayNames: names(7, day, {weekday: "long"}),
			AbbreviatedDayNames: names(7, day, {weekday: "short"}),
			MonthNames: names(12, month, {month: "long"}).concat(""),
			AbbreviatedMonthNames: names(12, month, {month: "short"}).concat("")
		});
	}
})();
