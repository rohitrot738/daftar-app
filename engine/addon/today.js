// Rules that colour cells by their date, and filters by week, month or year, took today's date from Greenwich. In India that
// is still yesterday until half past five in the morning, while TODAY() already has the new day.
// Compiled together with the engine.
(function () {
	const Rule = AscCommonExcel.CConditionalFormattingRule.prototype, Time = Asc.cDate.prototype;

	/** The day that it is here, in the parts for Greenwich, which the engine reads. */
	function today(hours) {
		const now = new Date();
		return Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) + (hours || 0) * 36e5;
	}

	const period = Rule.getTimePeriod;
	Rule.getTimePeriod = function () { // it makes the time by itself
		const Real = Asc.cDate;
		Asc.cDate = function () { return new Real(today()); };
		try {
			return period.call(this);
		} finally {
			Asc.cDate = Real;
		}
	};

	// Only filters ask for it. Some add the difference to Greenwich afterwards, so it is an hour that stays in the same day then.
	Time.getCurrentDate = function () { return new Asc.cDate(today(12 + this.getTimezoneOffset() / 120)); };
})();
