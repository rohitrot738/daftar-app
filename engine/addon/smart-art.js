// SmartArt: a drawing that the engine makes of a list. Its list to read and to change, its other forms and colours, and
// repairs of the way the engine lays one out. The same for all three editors.
(function () {
	const Daftar = window["Daftar"];
	const DEEPEST = 9; // levels of a list, as in Office
	const its = AscFormat.SmartArt.prototype, making = AscFormat.SmartArtAlgorithm.prototype;
	const listOf = (smart) => smart.getDataModelFromData();

	// ---- repairs ----

	// The engine lays out most forms anew when their list changes. For these it does not, although what comes of it lies where
	// Office puts it (measured for each form with the drawing that Office made of it).
	const ALSO = ["AccentedPicture", "BasicChevronProcess", "BubblePictureList", "ChevronList", "ContinuousBlockProcess", "DescendingBlockList", "FramedTextPicture",
		"HorizontalPictureList", "IncreasingArrowsProcess", "ProcessArrows", "VaryingWidthList", "VerticalAccentList", "VerticalProcess"
	].map((name) => Asc["c_oAscSmartArtTypes"][name]);
	const canLayOut = its.isCanGenerateSmartArt;
	let isOurs = false; // only while the person changes one: a drawing that Office made stays as it is
	its.isCanGenerateSmartArt = function () {
		return isOurs || canLayOut.call(this);
	};
	const mayChange = (smart) => canLayOut.call(smart) || ALSO.includes(smart.getTypeOfSmartArt());
	const asOurs = function (smart, action) {
		const before = isOurs;
		isOurs = true;
		try {
			return smart.getTypeOfSmartArt() === CHEVRONS ? withLinesBelow(smart, action) : action();
		} finally {
			isOurs = before;
		}
	};

	// In the basic process of chevrons the lines below one begin a little under it. The engine asked how high it is too early, when it was as high as
	// the whole drawing. It is 0.4 times as high as wide in the end, so its width says the same.
	const CHEVRONS = Asc["c_oAscSmartArtTypes"]["BasicChevronProcess"], HIGH = 0.4;
	function withLinesBelow(smart, action) {
		const early = [], look = function (node) {
			(node.constrLst ? node.constrLst.list : []).forEach((one) => { if (one.type === AscFormat.Constr_type_t && one.forName === "desTx" && one.refType === AscFormat.Constr_type_h) early.push([one, one.fact]); });
			[...(node.list || []), ...(node.if || []), ...(node.else ? [node.else] : [])].forEach(look);
		};
		look(smart.layoutDef.layoutNode);
		const put = (type, by) => early.forEach(([one, fact]) => { one.refType = type; one.fact = fact * by; });
		put(AscFormat.Constr_type_w, HIGH);
		try {
			return action();
		} finally {
			put(AscFormat.Constr_type_h, 1);
		}
	}

	// Files of Office 2007 have only the list and no drawing. The engine left the place empty for the forms that it does not lay out.
	const layOut = its.generateDrawingPart;
	its.generateDrawingPart = its.generateSmartArtDrawingPart = function () {
		const drawing = this.getDrawing();
		if (isOurs || canLayOut.call(this) || !drawing || drawing.spTree.length)
			return layOut.call(this);
		try {
			asOurs(this, () => layOut.call(this));
		} catch (error) {
			console.warn(error); // it stays empty, as before
		}
	};

	// Office sets these lines closer than others. The signs above Hindi letters reached out of their box then.
	const INDIAN = /[\u0900-\u0dff]/;
	const fillIn = AscFormat.TextAlgorithm.prototype.applyContentFilling;
	AscFormat.TextAlgorithm.prototype.applyContentFilling = function (shape) {
		fillIn.call(this, shape);
		const content = shape.txBody && shape.txBody.content;
		if (content)
			content.Content.forEach((paragraph) => { if (INDIAN.test(paragraph.GetText())) paragraph.Set_Spacing({Line: 1, LineRule: Asc.linerule_Auto}, false); });
	};

	// A point that nothing hangs on yet was not in here, and the engine stopped at it.
	const connections = AscFormat.CxnLst.prototype.getCxnMap;
	AscFormat.CxnLst.prototype.getCxnMap = function () {
		const map = connections.call(this), model = this.parent;
		if (model && model.ptLst)
			model.ptLst.list.forEach((point) => { map[point.modelId] = map[point.modelId] || {}; });
		return map;
	};

	// The engine read the list once and kept what it found, also when the list was another one after an undo.
	const PARENT = AscFormat.Cxn_type_parOf;
	const linksOf = (smart) => listOf(smart).cxnLst.list.filter((link) => link.type === PARENT);
	const keyOf = (smart) => linksOf(smart).map((link) => [link.srcId, link.destId, link.srcOrd].join()).join(";");
	const read = its.initSmartArtAlgorithm;
	its.initSmartArtAlgorithm = function () {
		const key = keyOf(this), tree = this.smartArtTree;
		if (tree && (tree.daftarKey !== key || tree.daftarLayout !== this.layoutDef))
			this.smartArtTree = null;
		read.call(this);
		this.smartArtTree.daftarKey = key;
		this.smartArtTree.daftarLayout = this.layoutDef;
	};

	// The parts that show an entry are points of the list, too. The engine took those that were there in the order in which they came,
	// so that an entry lost its own colour or size to another one when it was moved. New ones did not say to which entry they belong,
	// how branches hang there, and what they look like: a line between two entries was drawn as a black area.
	const plan = making.executeLayoutAlgorithms;
	making.executeLayoutAlgorithms = function () {
		if (isOurs) {
			const kept = this.daftarKept = new Map();
			listOf(this.smartart).ptLst.list.forEach(function (point) {
				if (point.type !== AscFormat.Point_type_pres || !point.prSet || !point.prSet.presAssocID)
					return;
				const key = point.prSet.presAssocID + point.prSet.presName;
				kept.has(key) ? kept.get(key).push(point) : kept.set(key, [point]);
			});
		}
		plan.call(this);
		this.daftarKept = null;
	};
	const presentAs = making.getPresNode;
	making.getPresNode = function (layoutNode) {
		const node = presentAs.call(this, layoutNode), about = this.getCurrentNode(), id = about.getModelId();
		if (this.daftarKept) {
			const its = this.daftarKept.get(id + layoutNode.name);
			if (its && its.length)
				node.presPoint = its.shift();
			else if (node.presPoint.parent && node.presPoint.prSet.presAssocID !== id)
				node.presPoint = this.createPresNode(layoutNode.name, layoutNode.styleLbl, about).presPoint;
		}
		const {prSet} = node.presPoint, look = lookOf(layoutNode, about, this.getCurrentPresNode());
		if (!node.presPoint.parent) { // it is new: not in the list yet
			prSet.setPresAssocID(id);
			prSet.setPresStyleLbl(look);
			layoutNode.varLst && prSet.setPresLayoutVars(layoutNode.varLst.createDuplicate());
		} else if (isOurs && look && look !== prSet.presStyleLbl && look.replace(/\d$/, "") === (prSet.presStyleLbl || "").replace(/\d$/, "")) // now on another level
			prSet.setPresStyleLbl(look);
		return node;
	};
	/** The name of the look that Office gives to such a part, or null for one that only holds others together. */
	function lookOf(layoutNode, about, above) {
		if (layoutNode.styleLbl)
			return layoutNode.styleLbl;
		const shape = firstOf(layoutNode, "shape"), isSeen = Boolean(shape) && shape.type !== null && shape.type !== AscFormat.LayoutShapeType_outputShapeType_none;
		if (!about.isParNode() && !about.isSibNode())
			return !isSeen ? null : about.point.type === AscFormat.Point_type_asst ? "asst1" : "node" + Math.min(4, Math.max(1, about.depth));
		const alg = firstOf(layoutNode, "alg"), before = above && above.presPoint && above.presPoint.prSet && above.presPoint.prSet.presStyleLbl;
		if (alg && alg.type === AscFormat.Alg_type_conn) {
			const kind = alg.param.some((one) => one.type === AscFormat.Param_type_dim && one.val === "1D") ? "1D" : "2D";
			return about.isParNode() ? "parChTrans" + kind + Math.min(4, Math.max(1, about.depth)) : "sibTrans" + kind + "1";
		}
		return /Trans/.test(before || "") ? before : isSeen ? "sibTrans2D1" : null; // the words on a line look like the line
	}
	/** What lays this node out ("alg"), or its form ("shape"). It may stand behind a question: then it is the first answer. */
	function firstOf(node, key) {
		if (key === "alg" ? node.alg : node.shape)
			return key === "alg" ? node.alg : node.shape;
		for (const one of [...(node.list || []), ...(node.if || []), ...(node.else ? [node.else] : [])]) {
			const found = one instanceof AscFormat.LayoutNode ? null : firstOf(one, key);
			if (found)
				return found;
		}
		return null;
	}
	/** Counts the parts of the same look, as Office does. */
	function count(smart) {
		const alike = {};
		smart.smartArtTree.forEachPresFromTop(function ({presPoint}) {
			const {prSet} = presPoint, key = prSet.presStyleLbl ? prSet.presName + ":" + prSet.presStyleLbl : "";
			key ? (alike[key] = alike[key] || []).push(prSet) : prSet.presStyleCnt === 0 || prSet.setPresStyleCnt(0);
		});
		Object.values(alike).forEach((all) => all.forEach(function (prSet, i) {
			prSet.presStyleIdx === i || prSet.setPresStyleIdx(i);
			prSet.presStyleCnt === all.length || prSet.setPresStyleCnt(all.length);
		}));
	}

	// ---- the chosen one ----

	/** The SmartArt that is chosen, as a whole or in one of its parts, when it is the only thing that is. */
	function chosen(api) {
		const controller = api.getGraphicController();
		if (!controller)
			return null;
		const group = controller.selection.groupSelection, all = group && group.selectedObjects.length ? group.selectedObjects : controller.selectedObjects;
		const found = new Set(all.map(function (one) {
			while (one && one.getObjectType() !== AscDFH.historyitem_type_SmartArt)
				one = one.group;
			return one || null;
		}));
		const [smart] = found;
		return found.size === 1 && smart && smart.isCorretDataModel() ? smart : null;
	}

	/** "whole": one SmartArt is all that is chosen. "part": it is something in one. Else null. */
	Daftar["inSmartArt"] = function (api) {
		if (!chosen(api))
			return null;
		const group = api.getGraphicController().selection.groupSelection;
		return group && group.selectedObjects.length ? "part" : "whole";
	};
	/** The entries that the chosen parts show. */
	function shownThere(api) {
		const group = api.getGraphicController().selection.groupSelection;
		return (group ? group.selectedObjects : []).flatMap((shape) => shape.getSmartArtPointContent && shape.getSmartArtPointContent() || []).map((node) => node.point.modelId);
	}

	/** Its list as a tree: [{point, link, children}], and the same for the root. */
	function treeOf(smart) {
		const model = listOf(smart), points = model.ptLst.getPtMap(), links = {}, seen = new Set();
		linksOf(smart).forEach((link) => (links[link.srcId] = links[link.srcId] || []).push(link));
		const nodeOf = function (point, link, parent) {
			const node = {point, link, parent, children: []};
			seen.add(point);
			(links[point.modelId] || []).slice().sort((a, b) => a.srcOrd - b.srcOrd).forEach(function (link) {
				const child = points[link.destId];
				if (child && !seen.has(child))
					node.children.push(nodeOf(child, link, node));
			});
			return node;
		};
		return nodeOf(model.getMainPoint(), null, null);
	}
	const inOrder = (root) => root.children.flatMap((node) => [node, ...inOrder(node)]);
	const levelOf = (node) => (node.parent ? levelOf(node.parent) + 1 : 0);
	const depthOf = (node) => 1 + Math.max(0, ...node.children.map(depthOf));
	const isHelper = (node) => node.point.type === AscFormat.Point_type_asst;

	const textOf = function (point) {
		const content = point.t && point.t.content;
		if (!content || point.prSet && point.prSet.phldr)
			return "";
		return content.Content.map((paragraph) => paragraph.GetText({ParaEndToSpace: false, NewLineSeparator: "\n"})).join("\n").trim();
	};

	/** Whether something in the plan of this form asks for that: a side to begin at, or the way that branches hang. */
	const asksFor = function (smart, arg) {
		const search = (node) => node.arg === arg || [...(node.list || []), ...(node.if || []), ...(node.else ? [node.else] : [])].some(search);
		return Boolean(smart.layoutDef && smart.layoutDef.layoutNode) && search(smart.layoutDef.layoutNode);
	};
	/** The points that say how the parts for this node are laid out, or those for the whole. */
	const shownBy = function (smart, point) {
		const model = listOf(smart), points = model.ptLst.getPtMap(), id = point.modelId;
		return model.ptLst.list.filter((one) => one.type === AscFormat.Point_type_pres && one.prSet && one.prSet.presAssocID === id && points[one.modelId]);
	};
	const turned = (smart) => shownBy(smart, listOf(smart).getMainPoint()).find((one) => one.prSet.presLayoutVars && one.prSet.presLayoutVars.dir !== null);
	const BRANCHES = {"both": AscFormat.HierBranch_val_init, "standard": AscFormat.HierBranch_val_std, "left": AscFormat.HierBranch_val_l, "right": AscFormat.HierBranch_val_r, "hanging": AscFormat.HierBranch_val_hang};
	const branchPoint = (smart, node) => shownBy(smart, node.point).find((one) => one.prSet.presLayoutVars && one.prSet.presLayoutVars.hierBranch !== null);
	function branchOf(smart, node) {
		const point = branchPoint(smart, node);
		if (!point)
			return null;
		const value = point.prSet.presLayoutVars.hierBranch;
		return Object.keys(BRANCHES).find((name) => BRANCHES[name] === value);
	}

	// ---- colours ----

	const BY = "urn:microsoft.com/office/officeart/2005/8/colors/";
	const LINES = {"node0": 1, "node1": 1, "lnNode1": 1, "alignNode1": 1, "node2": 1, "node3": 1, "node4": 1, "asst0": 1, "asst1": 1, "asst2": 1, "asst3": 1, "asst4": 1};
	const WHITE = 12, TEXT_COLOUR = 15, DARK = 9;
	const colour = (id) => AscFormat.CreateSchemeUnicolorWithMods(id, []);
	/** The colours of the design for a SmartArt, under the name that Office knows them by: accent1_2, accent1_1 (only the lines), colorful1, dark2_2. */
	function coloursFor(name) {
		return AscFormat.ExecuteNoHistory(function () {
			const made = AscFormat.generateDefaultSmartArtColors(), [, kind, number, way] = /^([a-z]+)(\d)(?:_(\d))?$/.exec(name);
			const main = kind === "accent" ? Number(number) - 1 : kind === "dark" ? DARK : 0;
			made.setUniqueId(BY + name);
			made.catLst.list[0].setType(kind === "accent" ? "accent" + number : kind === "dark" ? "mainScheme" : "colorful");
			made.getStyleLblList().forEach(function (one) {
				[one.fillClrLst, one.linClrLst, one.txFillClrLst].forEach((list) => list && list.list.forEach((uni) => { if (uni.color.id === 0) uni.color.setId(main); }));
				const put = (list, ids) => { list.list.length = 0; ids.forEach((id) => list.addToLst(list.list.length, colour(id))); };
				if (way === "1" && LINES[one.name]) {
					put(one.fillClrLst, [WHITE]);
					put(one.linClrLst, [main]);
					put(one.txFillClrLst, [TEXT_COLOUR]);
				} else if (kind === "colorful" && /^(node1|alignNode1|lnNode1|sibTrans2D1|sibTrans1D1|vennNode1)$/.test(one.name)) {
					const mods = one.fillClrLst.list[0].Mods;
					put(one.fillClrLst, [1, 2, 3, 4, 5]);
					if (mods)
						one.fillClrLst.list.forEach((uni) => uni.setMods(mods.createDuplicate()));
				} else if (kind === "colorful" && /^node[234]$/.test(one.name))
					put(one.fillClrLst, [Number(one.name.slice(-1)) - 1]);
			});
			return made;
		}, null, []);
	}

	const COLOURS = ["colorful1", ...[1, 2, 3, 4, 5, 6].flatMap((number) => ["accent" + number + "_2", "accent" + number + "_1"]), "dark2_2", "dark2_1"];
	/** What coloursFor() can make: {"name", "dots": the colours that its parts have in the design of the file}. */
	Daftar["smartColourChoices"] = function (api) {
		const its = chosen(api).getParentObjects(), hexOf = function (uni) {
			uni.Calculate(its.theme, its.slide, its.layout, its.master, {R: 0, G: 0, B: 0, A: 255});
			return "#" + [uni.RGBA.R, uni.RGBA.G, uni.RGBA.B].map((part) => part.toString(16).padStart(2, "0")).join("").toUpperCase();
		};
		return COLOURS.map(function (name) {
			const {fillClrLst, linClrLst} = coloursFor(name).getStyleLblList().find((one) => one.name === "node1");
			return {"name": name, "dots": [...fillClrLst.list, ...(name.endsWith("_1") ? linClrLst.list : [])].map(hexOf)};
		});
	};

	// ---- what the menu reads ----

	/**
	 * @returns {object|null}  "type": its form, or undefined for one that the engine does not know. "canChange": whether it is laid out anew when its list changes.
	 *   "entries": [{"id", "text", "level" (from 1), "isHelper", "hasChildren", "isFirst", "isLast", "isChosen", "branches"}]. "isReversed": undefined when the form knows no sides
	 */
	Daftar["smartArt"] = function (api) {
		const smart = chosen(api);
		if (!smart)
			return null;
		const point = turned(smart), here = shownThere(api), {colorsDef} = smart, id = colorsDef && colorsDef.uniqueId || "";
		return {
			"type": smart.getTypeOfSmartArt(),
			"canChange": mayChange(smart),
			"hasHelpers": asksFor(smart, AscFormat.If_arg_hierBranch),
			"isReversed": asksFor(smart, AscFormat.If_arg_dir) ? Boolean(point) && point.prSet.presLayoutVars.dir === AscFormat.DiagramDirection_val_rev : undefined,
			"colours": id.startsWith(BY) ? id.slice(BY.length) : "",
			"entries": inOrder(treeOf(smart)).map(function (node) {
				const {children} = node.parent, place = children.indexOf(node);
				return {
					"id": node.point.modelId, "text": textOf(node.point), "level": levelOf(node), "isHelper": isHelper(node), "hasChildren": node.children.length > 0,
					"isFirst": place === 0, "isLast": place === children.length - 1, "isChosen": here.includes(node.point.modelId), "branches": branchOf(smart, node)
				};
			})
		};
	};

	// ---- changes ----

	/** One change of the chosen one, as one step to undo. It is laid out anew then. */
	function change(api, action, isAnyForm) {
		const smart = chosen(api), controller = api.getGraphicController();
		if (!smart || !isAnyForm && !mayChange(smart))
			return;
		let answer;
		controller.checkSelectedObjectsAndCallback(function () {
			const main = smart.getMainGroup();
			main.resetInternalSelection && main.resetInternalSelection();
			if (controller.selection.groupSelection)
				controller.resetInternalSelection();
			answer = action(smart);
			rebuild(api, smart);
		}, [], false, AscDFH.historydescription_Document_ApplyImagePrWithUrl, []);
		return answer;
	}

	function rebuild(api, smart) {
		listOf(smart).ptLst.list.forEach(function (point) { // the engine needs one also where nobody has written
			if (point.type !== AscFormat.Point_type_pres && !point.t)
				point.setT(AscFormat.CreateTextBodyFromString("", api.getDrawingDocument(), point));
		});
		const lost = smart.getDrawing().spTree.slice(); // their history begins here: the step can be taken back
		asOurs(smart, function () {
			smart.smartArtTree = null;
			smart.checkDataModel();
			count(smart);
			smart.generateDrawingPart();
		});
		lost.forEach((shape) => { shape.selected = false; });
		smart.setRecalculateInfo();
		smart.addToRecalculate();
	}

	const newId = () => "{" + window.crypto.randomUUID().toUpperCase() + "}";
	function newPoint(api, model, type, link) {
		const point = new AscFormat.Point();
		point.setModelId(newId());
		point.setType(type);
		if (link)
			point.setCxnId(link);
		point.setPrSet(new AscFormat.PrSet());
		point.setSpPr(new AscFormat.CSpPr());
		point.setT(AscFormat.CreateTextBodyFromString("", api.getDrawingDocument(), point));
		model.ptLst.addToLst(model.ptLst.list.length, point);
		return point;
	}
	/** A new entry with nothing in it. It is not in the tree yet. */
	function newNode(api, smart, type) {
		const model = listOf(smart), point = newPoint(api, model, type);
		point.prSet.setPhldrT(words());
		point.prSet.setPhldr(true);
		const link = new AscFormat.Cxn();
		link.setModelId(newId());
		link.setType(PARENT);
		link.setDestId(point.modelId);
		link.setDestOrd(0);
		link.setParTransId(newPoint(api, model, AscFormat.Point_type_parTrans, link.modelId).modelId);
		link.setSibTransId(newPoint(api, model, AscFormat.Point_type_sibTrans, link.modelId).modelId);
		model.cxnLst.addToLst(model.cxnLst.list.length, link);
		return {point, link, parent: null, children: []};
	}
	/** Puts a node there and takes it away from where it was. */
	function place(node, parent, at) {
		if (node.parent)
			node.parent.children.splice(node.parent.children.indexOf(node), 1);
		node.parent = parent;
		parent.children.splice(at, 0, node);
	}
	/** The links say again what the tree says. */
	function write(smart, root) {
		const kept = new Set(), {cxnLst} = listOf(smart);
		inOrder(root).forEach(function ({link, parent}) {
			const order = parent.children.findIndex((one) => one.link === link);
			kept.add(link);
			if (link.srcId !== parent.point.modelId)
				link.setSrcId(parent.point.modelId);
			if (link.srcOrd !== order)
				link.setSrcOrd(order);
		});
		for (let i = cxnLst.list.length - 1; i >= 0; --i)
			if (cxnLst.list[i].type === PARENT && !kept.has(cxnLst.list[i]))
				cxnLst.removeFromLst(i);
	}

	// What can be done with an entry. Each gives the entry that the person goes on with, or nothing when there is no such step.
	const STEPS = {
		"add": (node, root, make) => { const one = make(); place(one, node.parent, node.parent.children.indexOf(node) + 1); return one; },
		"addBelow": (node, root, make) => { const one = make(); place(one, node, node.children.length); return one; },
		"addHelper": (node, root, make) => { const one = make(AscFormat.Point_type_asst); place(one, node, node.children.filter(isHelper).length); return one; },
		"remove": function (node, root) {
			const all = inOrder(root), next = all[all.indexOf(node) + 1] || all[all.indexOf(node) - 1], {parent} = node, at = parent.children.indexOf(node);
			parent.children.splice(at, 1, ...node.children); // what hung on it stays, a level higher
			node.children.forEach((child) => { child.parent = parent; });
			return next;
		},
		"up": (node) => { const {parent} = node; place(node, parent, parent.children.indexOf(node) - 1); return node; },
		"down": (node) => { const {parent} = node; place(node, parent, parent.children.indexOf(node) + 1); return node; },
		"promote": function (node) { // the lines behind it stay where they are in the list, so they belong to it now
			const {parent} = node, behind = parent.children.slice(parent.children.indexOf(node) + 1);
			behind.forEach((one) => place(one, node, node.children.length));
			place(node, parent.parent, parent.parent.children.indexOf(parent) + 1);
			return node;
		},
		"demote": function (node) {
			const {parent} = node, above = parent.children[parent.children.indexOf(node) - 1];
			place(node, above, above.children.length);
			return node;
		}
	};

	/** Whether this step can be made with this entry. */
	function canStep(step, node, count) {
		const {parent} = node, at = parent.children.indexOf(node);
		switch (step) {
			case "addBelow": case "addHelper": return levelOf(node) < DEEPEST;
			case "remove": return count > 1;
			case "up": return at > 0;
			case "down": return at < parent.children.length - 1;
			case "promote": return Boolean(parent.parent);
			case "demote": return at > 0 && levelOf(node) + depthOf(node) <= DEEPEST;
			default: return true;
		}
	}

	/**
	 * Changes the list of the chosen SmartArt.
	 * @param {string} step  a key of STEPS
	 * @param {string} [id]  the entry it is about, or none: then it is the last one
	 * @returns {string|undefined}  the entry to go on with
	 */
	Daftar["changeSmartList"] = (api, step, id) => change(api, function (smart) {
		const root = treeOf(smart), all = inOrder(root), node = all.find((one) => one.point.modelId === id) || all[all.length - 1];
		const make = (type) => newNode(api, smart, type === undefined ? AscFormat.Point_type_node : type);
		if (!node) { // the list is empty
			if (step !== "add")
				return;
			const first = make();
			place(first, root, 0);
			write(smart, root);
			return first.point.modelId;
		}
		if (!canStep(step, node, all.length))
			return node.point.modelId;
		const next = STEPS[step](node, root, make);
		write(smart, root);
		return next && next.point.modelId;
	});
	/** Whether changeSmartList() would do something. */
	Daftar["canChangeSmartList"] = function (api, step, id) {
		const smart = chosen(api);
		if (!smart || !mayChange(smart))
			return false;
		const all = inOrder(treeOf(smart)), node = all.find((one) => one.point.modelId === id) || all[all.length - 1];
		return node ? canStep(step, node, all.length) : step === "add";
	};

	/** What an entry says. The look of its first letter stays for all of it. A promise: the letters may have to be loaded. */
	Daftar["setSmartText"] = (api, id, text) => withLetters(api, text).then(() => change(api, function (smart) {
		const node = inOrder(treeOf(smart)).find((one) => one.point.modelId === id);
		if (!node)
			return;
		const {point} = node, before = point.t, first = before && before.content && before.content.Content[0], run = first && first.Content.find((one) => one.Type === para_Run && !one.Is_Empty());
		const body = AscFormat.CreateTextBodyFromString(text, api.getDrawingDocument(), point);
		if (before) {
			before.bodyPr && body.setBodyPr(before.bodyPr.createDuplicate());
			before.lstStyle && body.setLstStyle(before.lstStyle.createDuplicate());
		}
		body.content.Content.forEach(function (paragraph) {
			first && paragraph.Set_Pr(first.Pr.Copy());
			run && paragraph.Content.forEach((one) => { if (one.Type === para_Run) one.Set_Pr(run.Pr.Copy()); });
		});
		point.setT(body);
		point.prSet || point.setPrSet(new AscFormat.PrSet());
		point.prSet.setPhldr(text ? null : true);
		if (!text && !point.prSet.phldrT)
			point.prSet.setPhldrT(words());
	}));

	/** @param {"accent1_2"|string} name  see coloursFor() */
	Daftar["setSmartColours"] = (api, name) => change(api, function (smart) {
		const colours = coloursFor(name), {prSet} = listOf(smart).getMainPoint();
		smart.setColorsDef(colours);
		prSet.setCsTypeId(BY + name);
		prSet.setCsCatId(colours.catLst.list[0].type);
	});

	/** From right to left, or as it was meant. */
	Daftar["setSmartReversed"] = (api, isReversed) => change(api, function (smart) {
		const [point] = [turned(smart), ...shownBy(smart, listOf(smart).getMainPoint())].filter(Boolean), vars = varsOf(point);
		vars.setDir(isReversed ? AscFormat.DiagramDirection_val_rev : AscFormat.DiagramDirection_val_norm);
		point.prSet.setPresLayoutVars(vars);
	});
	const varsOf = (point) => (point.prSet.presLayoutVars ? point.prSet.presLayoutVars.createDuplicate() : new AscFormat.VarLst());

	/** How the entries below this one hang on it. @param {"both"|"standard"|"left"|"right"|"hanging"} way */
	Daftar["setSmartBranches"] = (api, id, way) => change(api, function (smart) {
		const node = inOrder(treeOf(smart)).find((one) => one.point.modelId === id), point = node && branchPoint(smart, node);
		if (!point)
			return;
		const vars = varsOf(point);
		vars.setHierBranch(BRANCHES[way]);
		point.prSet.setPresLayoutVars(vars);
	});

	// ---- forms ----

	const files = AscCommon.g_oBinarySmartArts, loading = {};
	const once = (key, load) => loading[key] || (loading[key] = load()); // asked for a second time while it loads, the engine never answers
	const words = () => "[" + AscCommon.translateManager.getValue("Text") + "]";
	/** Makes ready what smartPicture() needs, and with a form also what is needed to make one of it. */
	Daftar["readyForSmartArt"] = function (api, type) {
		const pictures = once("pictures", () => files.checkLoadDrawing());
		if (type === undefined)
			return pictures;
		return pictures.then(() => once(type, () => files.checkLoadData(type))).then(() => withLetters(api, words()));
	};
	const withLetters = (api, text) => new Promise((done) => AscFonts.FontPickerByCharacter.checkText(text, api, done));

	const pictures = {};
	/** The address of a small picture of this form. */
	Daftar["smartPicture"] = function (api, type) {
		if (!pictures[type])
			pictures[type] = api.smartArtPreviewManager.createSmartArtPreview(type).canvas.toDataURL();
		return pictures[type];
	};
	/** Whether the list of a SmartArt of this form can be changed. */
	Daftar["canChangeForm"] = function (type) {
		const one = AscFormat.ExecuteNoHistory(() => new AscFormat.SmartArt(), null, []);
		one.getTypeOfSmartArt = () => type;
		return mayChange(one);
	};

	const fill = its.fillByPreset;
	its.fillByPreset = function (type, isOnlyDrawing) { // what stands in an empty one, in the language of the app
		const made = fill.call(this, type, isOnlyDrawing);
		if (!isOnlyDrawing && this.dataModel)
			listOf(this).ptLst.list.forEach((point) => { if (point.prSet && point.prSet.phldrT) point.prSet.setPhldrT(words()); });
		return made;
	};

	/**
	 * Adds one of this form, which readyForSmartArt() has made ready. It is chosen then.
	 * @param {object} [box]  the empty box on a slide that it takes the place of, as the engine tells of one
	 */
	Daftar["addSmartArt"] = function (api, type, box) {
		const make = function () {
			const smart = new AscFormat.SmartArt();
			smart.fillByPreset(type);
			return smart;
		};
		if (api.getEditorId() === AscCommon.c_oEditorId.Word) {
			const document = api.WordControl.m_oLogicDocument;
			Daftar["inOneStep"](document, function () {
				const smart = make();
				smart.fitToPageSize();
				document.AddInlineImage(null, null, null, smart);
				smart.generateDrawingPart();
			});
			return;
		}
		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Document_AddSmartArt);
		api._createSmartArt(make(), box);
		const controller = api.getGraphicController();
		controller.clearTrackObjects();
		controller.clearPreTrackObjects();
		controller.updateOverlay();
		controller.changeCurrentState(new AscFormat.NullState(controller));
		controller.updateSelectionState();
	};

	/** The same list in another form, which readyForSmartArt() has made ready. */
	Daftar["changeSmartForm"] = (api, type) => Daftar["canChangeForm"](type) && change(api, function (smart) {
		const other = AscFormat.ExecuteNoHistory(() => new AscFormat.SmartArt().fillByPreset(type), null, []);
		const {prSet} = listOf(smart).getMainPoint(), {prSet: its} = listOf(other).getMainPoint();
		smart.setLayoutDef(other.layoutDef.createDuplicate());
		prSet.setLoTypeId(its.loTypeId);
		prSet.setLoCatId(its.loCatId);
	}, true);
})();
