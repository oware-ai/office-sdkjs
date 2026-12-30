/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * What a script changed in a presentation, as the objects that a person making the same changes would have locked.
 * See common/ScriptLocks.js and CPresentation.Document_Is_SelectionLocked.
 */
(function (window) {
	const MAX_TEXT = 100;
	const OBJECT = c_oAscLockTypeElemPresentation.Object;
	const SLIDE = c_oAscLockTypeElemPresentation.Slide;

	/**
	 * What is locked for a change of a slide, a layout, a master or the presentation: the lock, and its name for the caller.
	 * What is not here needs no lock: things put next to the ones of others, and the numbers and sizes of the slides,
	 * which follow from other changes.
	 */
	const PART_LOCKS = {};
	const setPartLock = function (lock, types) {
		types.forEach(function (type) { PART_LOCKS[AscDFH["historyitem_" + type]] = lock; });
	};
	setPartLock("backgroundLock", ["SlideSetBg", "SlideLayoutSetBg", "SlideMasterSetBg"]);
	setPartLock("showLock", ["SlideSetShow", "SlideLayoutSetShow"]);
	setPartLock("transitionLock", ["SlideSetTransition", "SlideLayoutSetTransition", "SlideMasterSetTransition"]);
	setPartLock("timingLock", ["SlideSetTiming", "SlideLayoutSetTiming", "SlideMasterSetTiming"]);
	setPartLock("layoutLock", [
		"SlideSetLayout", "SlideSetClrMapOverride", "SlideSetShowPhAnim", "SlideSetShowMasterSp", "SlideSetCSldName",
		"SlideLayoutSetMaster", "SlideLayoutSetMatchingName", "SlideLayoutSetType", "SlideLayoutSetCSldName",
		"SlideLayoutSetShowPhAnim", "SlideLayoutSetShowMasterSp", "SlideLayoutSetClrMapOverride", "SlideLayoutSetHF", "SlideLayoutSetPreserve",
		"SlideMasterSetTxStyles", "SlideMasterSetCSldName", "SlideMasterSetClrMapOverride", "SlideMasterSetHF", "SlideMasterSetPreserve"
	]);
	setPartLock("themeLock", ["SlideMasterSetTheme", "Presentation_ChangeTheme", "Presentation_AddSlideMaster", "Presentation_RemoveSlideMaster"]);
	setPartLock("schemeLock", ["Presentation_ChangeColorScheme", "ThemeSetColorScheme"]);
	setPartLock("slideSizeLock", ["Presentation_SlideSize", "Presentation_NotesSz", "Presentation_SetFirstSlideNum"]);
	setPartLock("hdrFtrLock", ["Presentation_SetShowSpecialPlsOnTitleSld"]);
	setPartLock("defaultTextStyleLock", ["Presentation_SetDefaultTextStyle"]);
	setPartLock("viewPrLock", ["Presentation_ViewPr"]);

	/**
	 * @param {AscCommonSlide.CPresentation} presentation
	 * @constructor
	 * @extends {AscCommon.CScriptLocksBase}
	 */
	function CScriptLocks(presentation) {
		AscCommon.CScriptLocksBase.call(this, presentation, AscCommon.CollaborativeEditing);

		// What is on them goes with them
		this.removedSlides = new Set();
	}
	CScriptLocks.prototype = Object.create(AscCommon.CScriptLocksBase.prototype);
	CScriptLocks.prototype.constructor = CScriptLocks;

	CScriptLocks.prototype.addChange = function (change) {
		const object = change.GetClass();
		if (!object || this.made.has(object.Get_Id()))
			return;

		if (object === this.document && AscDFH.historyitem_Presentation_RemoveSlide === change.Type)
			change.Items.forEach(this.addRemovedSlide, this);
		else if (isSlide(object) || object === this.document || object instanceof AscCommonSlide.CNotes)
			this.addSlideChange(object, change);
		else if (object instanceof AscCommonSlide.SlideComments)
			this.addCommentsChange(object, change);
		else
			this.addOwner(object, change);
	};
	/** A slide, a layout, a master, notes or the presentation */
	CScriptLocks.prototype.addSlideChange = function (object, change) {
		const lock = PART_LOCKS[change.Type];
		if (lock)
			this.addPart(object[lock] ? object : this.document, lock);
		else if (AscDFH.historyitem_SlideMasterRemoveLayout === change.Type)
			change.Items.forEach(this.addRemovedSlide, this);
		else if (Array.isArray(change.Items) && object !== this.document) {
			this.checkSlide(object);
			if (!change.IsAdd())
				change.Items.forEach(function (drawing) { this.addDrawing(drawing, object); }, this);
		}
	};
	CScriptLocks.prototype.addCommentsChange = function (comments, change) {
		if (!Array.isArray(change.Items))
			return;
		if (comments === this.document.comments)
			this.addPart(this.document, "commentsLock");
		else if (!change.IsAdd())
			change.Items.forEach(function (comment) { this.addComment(comment, comments); }, this);
	};
	/** A part of a drawing, an animation, a comment, a theme or the properties of the file */
	CScriptLocks.prototype.addOwner = function (object, change) {
		const presentation = this.document;
		if (object instanceof AscCommonSlide.CSlideSize)
			return this.addPart(presentation, "slideSizeLock");
		if (object instanceof AscCommon.CComment)
			return this.addComment(object, object.Parent || object.slideComments);
		if (object === presentation.Core || object === presentation.CustomProperties)
			return this.addObject(object, {"type": OBJECT, "val": object.Get_Id(), "guid": object.Get_Id(), "objId": object.Get_Id()}, describeProperties);
		if (object instanceof AscFormat.CTheme)
			return this.addPart(presentation, PART_LOCKS[change.Type] || "themeLock");

		const drawing = AscCommon.ScriptLocks.getDrawingOf(object);
		if (drawing)
			return this.addDrawing(drawing, drawing.parent);

		const seen = new Set();
		let isTiming = false;
		while (object && !seen.has(object)) {
			seen.add(object);
			isTiming = isTiming || object instanceof AscFormat.CTiming;
			if (isSlide(object) || object === presentation)
				return isTiming && this.addPart(object, "timingLock");
			object = AscCommon.ScriptLocks.getParent(object);
		}
	};
	CScriptLocks.prototype.addDrawing = function (drawing, slide) {
		const main = drawing && drawing.getMainGroup && drawing.getMainGroup() || drawing;
		if (!main || !slide || this.made.has(main.Get_Id()))
			return;
		this.checkSlide(slide);
		this.addObject(main, getRequest(main, slide), describeDrawing.bind(null, this.document, slide), this.removedSlides.has(slide));
	};
	CScriptLocks.prototype.addComment = function (comment, comments) {
		const slide = comments && comments.slide;
		if (!isSlide(slide))
			return this.addPart(this.document, "commentsLock");
		if (this.made.has(comment.Get_Id()))
			return;
		this.checkSlide(slide);
		this.addObject(comment, getRequest(comment, slide), describeComment.bind(null, this.document, slide), this.removedSlides.has(slide));
	};
	/**
	 * @param {object} owner a slide or the presentation
	 * @param {string} name of the lock
	 * @param {boolean} [isOnlyChecked]
	 */
	CScriptLocks.prototype.addPart = function (owner, name, isOnlyChecked) {
		const lock = owner[name];
		if (!lock || this.made.has(owner.Get_Id()))
			return;
		if (owner !== this.document && "deleteLock" !== name)
			this.checkSlide(owner);
		this.addObject(lock, {"type": SLIDE, "val": lock.Get_Id(), "guid": lock.Get_Id()}, describePart.bind(null, this.document, owner, name), isOnlyChecked);
	};
	/** Another person may be deleting the slide that something is changed on */
	CScriptLocks.prototype.checkSlide = function (slide) {
		this.addPart(slide instanceof AscCommonSlide.CNotes ? slide.slide : slide, "deleteLock", true);
	};
	CScriptLocks.prototype.addRemovedSlide = function (slide) {
		if (!slide || this.made.has(slide.Get_Id()))
			return;

		const presentation = this.document;
		this.addPart(slide, "deleteLock");

		// What only moved to another place is not removed
		if (-1 !== presentation.Slides.indexOf(slide))
			return;

		this.removedSlides.add(slide);
		// The server knows that these are on the slide, and refuses to lock it while others hold them
		["backgroundLock", "showLock", "transitionLock", "timingLock", "layoutLock"].forEach(function (name) {
			this.addPart(slide, name, true);
		}, this);
		const check = function (owner, describe, object) {
			this.addObject(object, null, describe.bind(null, presentation, owner), true);
		};
		slide.cSld.spTree.forEach(check.bind(this, slide, describeDrawing));
		if (slide.notes)
			slide.notes.cSld.spTree.forEach(check.bind(this, slide.notes, describeDrawing));
		if (slide.slideComments)
			slide.slideComments.comments.forEach(check.bind(this, slide, describeComment));
	};

	function isSlide(object) {
		return object instanceof AscCommonSlide.Slide || object instanceof AscCommonSlide.SlideLayout || object instanceof AscCommonSlide.MasterSlide;
	}
	function getRequest(object, slide) {
		const id = object.Get_Id();
		return {"type": OBJECT, "slideId": slide.deleteLock ? slide.deleteLock.Get_Id() : slide.Get_Id(), "objId": id, "guid": id};
	}
	/** Where it is: the position of the slide, or the kind of what is not a slide */
	function getPlace(presentation, owner) {
		const slide = owner instanceof AscCommonSlide.CNotes ? owner.slide : owner;
		const index = presentation.Slides.indexOf(slide);
		if (-1 !== index)
			return slide === owner ? {"slide": index} : {"slide": index, "notes": true};
		return owner instanceof AscCommonSlide.SlideLayout ? {"layout": owner.cSld.name || ""}
			: owner instanceof AscCommonSlide.MasterSlide ? {"master": presentation.slideMasters.indexOf(owner)} : {};
	}
	function describeDrawing(presentation, slide, drawing) {
		const content = drawing.getDocContent && drawing.getDocContent();
		return Object.assign({
			"type": "drawing",
			"id": drawing.Get_Id(),
			"name": drawing.getObjectName ? drawing.getObjectName() || "" : "",
			"text": content ? String(content.GetText() || "").trim().slice(0, MAX_TEXT) : ""
		}, getPlace(presentation, slide));
	}
	function describeComment(presentation, slide, comment) {
		return Object.assign({"type": "comment", "id": comment.Get_Id()}, getPlace(presentation, slide));
	}
	function describePart(presentation, owner, name) {
		const part = "deleteLock" === name ? {} : {"part": name.replace(/Lock$/, "")};
		return Object.assign({"type": owner === presentation ? "presentation" : "slide"}, part, getPlace(presentation, owner));
	}
	function describeProperties() {
		return {"type": "properties"};
	}

	/**
	 * @param {AscCommonSlide.CPresentation} presentation
	 * @returns {?function(function)} ends the script, or null while the changes of the former script wait for their locks
	 */
	function startScript(presentation) {
		if (AscCommon.CollaborativeEditing.isScriptWaiting)
			return null;

		const history = AscCommon.History, before = history.Index;
		presentation.StartAction(AscDFH.historydescription_BuilderScript);
		presentation.isScriptRunning = true;

		/** @param {function(boolean, ?object)} callback whether the changes were kept, and if not what was locked */
		return function (callback) {
			presentation.isScriptRunning = false;
			presentation.FinalizeAction(true);
			const pointCount = history.Index - before;
			if (pointCount <= 0) {
				callback(true);
				return;
			}

			const scriptLocks = new CScriptLocks(presentation);
			scriptLocks.collect(pointCount);
			const isAllowed = presentation.CanEdit();
			if (isAllowed && !scriptLocks.isLocked()) {
				scriptLocks.take(callback);
				return;
			}
			scriptLocks.undo();
			callback(false, isAllowed ? scriptLocks.getRefusal() : undefined);
		};
	}

	window['AscCommonSlide'] = window['AscCommonSlide'] || {};
	window['AscCommonSlide'].startScript = startScript;
})(window);
