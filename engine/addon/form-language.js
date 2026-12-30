// The small part of JavaScript that forms in PDFs count with. The engine would hand such a script to the browser, which our page
// forbids: a file from somebody else must not run anything in the app. Here a script is read word by word, and can reach nothing
// but the names it is given. It either does what it says, or nothing at all: whoever asks learns that it was not understood.
// Compiled together with the editor for documents, which the viewer of PDFs is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const MOST = 100000; // steps, against a script that never ends

	const SIGNS = [ // the longer ones first
		"===", "!==", "&&", "||", "==", "!=", "<=", ">=", "+=", "-=", "*=", "/=", "++", "--",
		"+", "-", "*", "/", "%", "<", ">", "=", "!", "?", ":", ";", ",", ".", "(", ")", "[", "]", "{", "}"
	];
	const ESCAPED = {"n": "\n", "r": "\r", "t": "\t", "b": "\b", "f": "\f", "v": "\v", "0": "\0"};
	const KNOWN = new Map([["true", true], ["false", false], ["null", null], ["undefined", undefined], ["NaN", NaN], ["Infinity", Infinity]]);
	const NOT_HERE = ["function", "while", "do", "switch", "case", "try", "catch", "throw", "delete", "void", "in", "instanceof", "with", "class", "yield", "async", "await", "import", "export", "break", "continue"];

	const strange = (what) => { throw new Error("not understood: " + what); };

	/** @returns {{kind: "word"|"number"|"text"|"sign"|"end", value, isNewLine: boolean}[]} isNewLine: the first one of its line */
	function wordsOf(script) {
		const found = [];
		let at = 0, isNewLine = false;
		const put = function (kind, value, length) {
			found.push({kind: kind, value: value, isNewLine: isNewLine});
			isNewLine = false;
			at += length;
		};
		while (at < script.length) {
			const rest = script.slice(at), first = rest[0];
			const space = /^\s+/.exec(rest) || /^\/\/[^\n\r]*/.exec(rest) || /^\/\*[^]*?\*\//.exec(rest);
			if (space) {
				isNewLine = isNewLine || /[\n\r]/.test(space[0]);
				at += space[0].length;
				continue;
			}
			const word = /^[A-Za-z_$][\w$]*/.exec(rest), number = /^(?:0[xX][\da-fA-F]+|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)/.exec(rest);
			if (word) {
				put("word", word[0], word[0].length);
			} else if (number) {
				put("number", Number(number[0]), number[0].length);
			} else if ("\"" === first || "'" === first) {
				let text = "", end = 1;
				for (; rest[end] !== first; end++) {
					if (end >= rest.length || "\n" === rest[end])
						strange("a text without an end");
					if ("\\" !== rest[end]) {
						text += rest[end];
						continue;
					}
					const code = /^(?:u([\da-fA-F]{4})|x([\da-fA-F]{2}))/.exec(rest.slice(++end));
					if (code) {
						text += String.fromCharCode(parseInt(code[1] || code[2], 16));
						end += code[0].length - 1;
					} else {
						text += ESCAPED[rest[end]] || rest[end];
					}
				}
				put("text", text, end + 1);
			} else {
				const sign = SIGNS.find(function (one) { return 0 === rest.indexOf(one); });
				put("sign", sign || strange(first), sign ? sign.length : 0);
			}
		}
		found.push({kind: "end", value: "", isNewLine: true});
		return found;
	}

	// ---- what values can do ----

	const TEXTS = ["charAt", "charCodeAt", "concat", "indexOf", "lastIndexOf", "slice", "split", "substr", "substring", "toLowerCase", "toUpperCase", "toString", "trim"];
	const NUMBERS = ["toFixed", "toPrecision", "toString"];
	const LISTS = ["concat", "indexOf", "join", "push", "reverse", "slice"];
	const isPlain = (value) => null === value || "object" !== typeof value && "function" !== typeof value;
	const plain = (value) => (isPlain(value) ? value : Array.isArray(value) ? value.map(plain).join(",") : strange("a thing where a value belongs"));

	/** @returns {{get: () => *, set?: (value) => void}} */
	function partOf(thing, name) {
		if (thing instanceof Map) {
			if (!thing.has(name))
				strange(name);
			const part = thing.get(name);
			return part && part["get"] ? {get: part["get"], set: part["set"]} : {get: function () { return part; }};
		}
		if (Array.isArray(thing) && ("number" === typeof name || /^\d+$/.test(name)))
			return {get: function () { return thing[name]; }, set: function (value) { Number(name) < 10000 ? thing[name] = value : strange("so long a list"); }};
		if ("length" === name && (Array.isArray(thing) || "string" === typeof thing))
			return {get: function () { return thing.length; }};
		if ("string" === typeof thing && ("number" === typeof name || /^\d+$/.test(name)))
			return {get: function () { return thing[name]; }};
		const can = "string" === typeof thing ? TEXTS : "number" === typeof thing ? NUMBERS : Array.isArray(thing) ? LISTS : [];
		if (-1 === can.indexOf(name))
			strange(name);
		return {get: function () {
			return function () {
				const given = Array.prototype.slice.call(arguments);
				return thing[name].apply(thing, "concat" === name && Array.isArray(thing) ? given : given.map(plain));
			};
		}};
	}

	const COUNTS = {
		"+": function (a, b) { return plain(a) + plain(b); }, "-": function (a, b) { return plain(a) - plain(b); }, "*": function (a, b) { return plain(a) * plain(b); },
		"/": function (a, b) { return plain(a) / plain(b); }, "%": function (a, b) { return plain(a) % plain(b); },
		"<": function (a, b) { return plain(a) < plain(b); }, ">": function (a, b) { return plain(a) > plain(b); }, "<=": function (a, b) { return plain(a) <= plain(b); }, ">=": function (a, b) { return plain(a) >= plain(b); },
		"===": function (a, b) { return a === b; }, "!==": function (a, b) { return a !== b; },
		"==": function (a, b) { return isPlain(a) && isPlain(b) ? a == b : a === b; }, "!=": function (a, b) { return !COUNTS["=="](a, b); }
	};
	const RANKS = [["==", "!=", "===", "!=="], ["<", ">", "<=", ">="], ["+", "-"], ["*", "/", "%"]]; // the later ones bind more

	// ---- reading: every part becomes a function that does it ----

	/**
	 * @param {string} script
	 * @param {Map<string, *>} names  what it can reach: values, functions, and Maps with parts of their own. A part with {get, set} is one that it can change
	 * @throws {Error} it is not understood, and nothing has happened. Or it met something strange on its way
	 */
	Daftar["runScript"] = function (script, names) {
		const words = wordsOf(script), own = new Map(), used = new Set();
		let at = 0, steps = 0;

		const now = () => words[at];
		const is = (value) => "sign" === now().kind && value === now().value;
		const isWord = (value) => "word" === now().kind && value === now().value;
		const take = (value) => (is(value) ? !!++at : false);
		const takeWord = (value) => (isWord(value) ? !!++at : false);
		const need = (value) => take(value) || strange(now().value + " instead of " + value);
		const count = () => { if (++steps > MOST) strange("a script without an end"); };

		/** Something that has a value, and perhaps can get another one. */
		const value = (get) => ({get: get, set: null});
		const place = (find) => ({
			get: function () { return find().get(); },
			set: function (given) { const {set} = find(); set ? set(given) : strange("a change of what cannot change"); }
		});

		function nameHere(name) {
			if (-1 !== NOT_HERE.indexOf(name))
				strange(name);
			if (KNOWN.has(name))
				return value(function () { return KNOWN.get(name); });
			used.add(name);
			return place(function () {
				if (own.has(name))
					return {get: function () { return own.get(name); }, set: function (given) { own.set(name, given); }};
				return {get: function () { return names.get(name); }};
			});
		}

		function list(end) {
			const parts = [];
			while (!take(end)) {
				parts.push(whole());
				if (!is(end))
					need(",");
			}
			return function () { return parts.map(function (part) { return part.get(); }); };
		}

		function first() {
			const word = now();
			at++;
			if ("number" === word.kind || "text" === word.kind)
				return value(function () { return word.value; });
			if ("sign" === word.kind && "(" === word.value) {
				const inside = all();
				need(")");
				return inside;
			}
			if ("sign" === word.kind && "[" === word.value)
				return value(list("]"));
			if ("word" !== word.kind)
				strange(word.value || "the end");
			if ("new" === word.value) {
				if (!takeWord("Array"))
					strange("new " + now().value);
				const given = take("(") ? list(")") : function () { return []; };
				return value(function () {
					const parts = given();
					return 1 === parts.length && "number" === typeof parts[0] ? parts[0] < 10000 ? new Array(parts[0]).fill(undefined) : strange("so long a list") : parts;
				});
			}
			return nameHere(word.value);
		}

		function withParts() {
			let thing = first();
			for (;;) {
				const its = thing;
				if (take(".")) {
					const word = now();
					if ("word" !== word.kind)
						strange(word.value);
					at++;
					thing = place(function () { return partOf(its.get(), word.value); });
				} else if (take("[")) {
					const name = all();
					need("]");
					thing = place(function () { return partOf(its.get(), plain(name.get())); });
				} else if (take("(")) {
					const given = list(")");
					thing = value(function () {
						count();
						const does = its.get();
						return "function" === typeof does ? does.apply(null, given()) : strange("something that does nothing");
					});
				} else {
					return thing;
				}
			}
		}

		function one() {
			if (take("!")) {
				const what = one();
				return value(function () { const now = what.get(); return isPlain(now) ? !now : false; });
			}
			if (take("-")) {
				const what = one();
				return value(function () { return -plain(what.get()); });
			}
			if (take("+")) {
				const what = one();
				return value(function () { return +plain(what.get()); });
			}
			if (takeWord("typeof")) {
				const what = one();
				return value(function () { const now = what.get(); return now instanceof Map ? "object" : typeof now; });
			}
			const isFirst = is("++") || is("--"), step = isFirst ? "++" === words[at++].value ? 1 : -1 : 0;
			const thing = withParts();
			if (!isFirst && !((is("++") || is("--")) && !now().isNewLine))
				return thing;
			if (!thing.set)
				strange("a change of a value");
			const by = isFirst ? step : "++" === words[at++].value ? 1 : -1;
			return value(function () {
				const before = +plain(thing.get());
				thing.set(before + by);
				return isFirst ? before + by : before;
			});
		}

		function counted(rank) {
			if (rank === RANKS.length)
				return one();
			let left = counted(rank + 1);
			while ("sign" === now().kind && -1 !== RANKS[rank].indexOf(now().value)) {
				const does = COUNTS[words[at++].value], before = left, after = counted(rank + 1);
				left = value(function () { return does(before.get(), after.get()); });
			}
			return left;
		}
		function joined(sign, inner) {
			let left = inner();
			while (take(sign)) {
				const before = left, after = inner();
				left = value(function () {
					const now = before.get(), isTrue = isPlain(now) ? !!now : true;
					return isTrue === ("&&" === sign) ? after.get() : now;
				});
			}
			return left;
		}
		const both = () => joined("&&", function () { return counted(0); });
		const either = () => joined("||", both);

		/** One value, up to a comma. */
		function whole() {
			const thing = either();
			if (take("?")) {
				const yes = whole();
				need(":");
				const no = whole();
				return value(function () { const now = thing.get(); return (isPlain(now) ? now : true) ? yes.get() : no.get(); });
			}
			const sign = now().value;
			if ("sign" !== now().kind || -1 === ["=", "+=", "-=", "*=", "/="].indexOf(sign))
				return thing;
			if (!thing.set)
				strange("a change of a value");
			at++;
			const given = whole();
			return value(function () {
				const next = "=" === sign ? given.get() : COUNTS[sign[0]](thing.get(), given.get());
				thing.set(next);
				return next;
			});
		}
		function all() {
			let last = whole();
			while (take(",")) {
				const before = last, after = whole();
				last = value(function () { before.get(); return after.get(); });
			}
			return last;
		}

		// ---- sentences ----

		function ended() {
			if (!take(";") && !is("}") && "end" !== now().kind && !now().isNewLine)
				strange(now().value);
		}
		function made() {
			const begins = [];
			do {
				const word = now();
				if ("word" !== word.kind || KNOWN.has(word.value) || -1 !== NOT_HERE.indexOf(word.value))
					strange(word.value);
				at++;
				own.set(word.value, undefined);
				const given = take("=") ? whole() : null;
				begins.push(function () { own.set(word.value, given ? given.get() : own.get(word.value)); });
			} while (take(","));
			return function () { begins.forEach(function (begin) { begin(); }); };
		}
		const isMade = () => takeWord("var") || takeWord("let") || takeWord("const");
		const isTrue = (thing) => { const now = thing.get(); return isPlain(now) ? !!now : true; };

		function sentence() {
			if (take(";"))
				return function () {};
			if (take("{")) {
				const inside = [];
				while (!take("}"))
					inside.push(sentence());
				return function () { inside.forEach(function (one) { one(); }); };
			}
			if (takeWord("if")) {
				need("(");
				const asked = all();
				need(")");
				const yes = sentence(), no = takeWord("else") ? sentence() : function () {};
				return function () { count(); isTrue(asked) ? yes() : no(); };
			}
			if (takeWord("for")) {
				need("(");
				const begin = is(";") ? function () {} : isMade() ? made() : all().get;
				need(";");
				const asked = is(";") ? value(function () { return true; }) : all();
				need(";");
				const next = is(")") ? function () {} : all().get;
				need(")");
				const inside = sentence();
				return function () { for (begin(); isTrue(asked); next()) { count(); inside(); } };
			}
			const does = isMade() ? made() : all().get;
			ended();
			return function () { count(); does(); };
		}

		const sentences = [];
		while ("end" !== now().kind)
			sentences.push(sentence());
		used.forEach(function (name) { if (!own.has(name) && !names.has(name)) strange(name); });
		sentences.forEach(function (one) { one(); });
	};
})(window);
