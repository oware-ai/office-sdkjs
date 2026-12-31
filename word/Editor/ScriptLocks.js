/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * What a script changed in a text document, as the objects that a person making the same changes would have locked.
 * See common/ScriptLocks.js.
 */
(function (window)
{
	const MAX_TEXT = 100;

	/**
	 * @param logicDocument {AscWord.CDocument}
	 * @constructor
	 * @extends {AscCommon.CScriptLocksBase}
	 */
	function CScriptLocks(logicDocument)
	{
		AscCommon.CScriptLocksBase.call(this, logicDocument, logicDocument.CollaborativeEditing);

		this.removed   = new Set();
		this.isAllowed = true;
	}
	CScriptLocks.prototype = Object.create(AscCommon.CScriptLocksBase.prototype);
	CScriptLocks.prototype.constructor = CScriptLocks;

	/**
	 * @param pointCount {number} the number of history points the script made
	 * @returns {boolean} false if the changes may not be kept
	 */
	CScriptLocks.prototype.check = function(pointCount)
	{
		const logicDocument = this.document;
		if (this.editing.Get_GlobalLock())
			return false;

		// The rights to edit and the rules for forms, which are not about other people
		this.isAllowed = logicDocument.StartSelectionLockCheck(logicDocument.IsFillingFormMode()) && !this.history.checkLock(pointCount);
		this.editing.OnStart_CheckLock();
		if (!this.isAllowed)
			return false;

		this.collect(pointCount);

		// What only moved to another place is not removed
		this.removed.forEach(function(object)
		{
			if (!object.IsUseInDocument || !object.IsUseInDocument())
				this.addLock(object);
		}, this);

		return !this.isLocked();
	};
	CScriptLocks.prototype.addChange = function(change)
	{
		if (AscDFH.historyitem_Comments_Add === change.Type)
			return;
		if (AscDFH.historyitem_Comments_Remove === change.Type)
			return this.addLock(change.Comment);

		if (change.IsContentChange() && !change.IsAdd() && Array.isArray(change.Items))
			change.Items.forEach(this.addRemoved, this);

		// Other people's paragraphs and tables stay as they are when something is put next to them or taken away
		const object = change.GetClass();
		if (change.IsContentChange() && (object instanceof AscWord.CDocument || object instanceof AscWord.CDocumentContent))
			return;

		this.addOwner(object);
	};
	/** Everything inside of something removed is lost too */
	CScriptLocks.prototype.addRemoved = function(item)
	{
		if (!item)
			return;
		if (item instanceof AscCommonWord.CTableRow)
			return item.Content.forEach(this.addRemoved, this);
		if (item instanceof AscWord.CTableCell)
			return item.GetContent().Content.forEach(this.addRemoved, this);

		// Not all of these return the list
		const inside = [item], controls = [], removed = this.removed;
		if (item.GetAllParagraphs)
			item.GetAllParagraphs({All : true}, inside);
		if (item.GetAllTables)
			item.GetAllTables({All : true}, inside);
		if (item.GetAllDrawingObjects)
			item.GetAllDrawingObjects(inside);
		if (item.GetAllContentControls)
			item.GetAllContentControls(controls);

		inside.concat(controls).forEach(function(object)
		{
			if (object instanceof AscWord.Paragraph || object instanceof AscWord.CTable || object instanceof AscWord.CBlockLevelSdt || object instanceof AscWord.ParaDrawing)
				removed.add(object);
		});
	};
	/**
	 * The object that is locked for a change of a part of it: the paragraph for a run, the drawing for a shape, and so on
	 */
	CScriptLocks.prototype.addOwner = function(object)
	{
		const seen = new Set();
		let isFound = false;
		while (object && "object" === typeof object && !seen.has(object))
		{
			seen.add(object);

			// A person who types in a shape holds the shape as well
			if (!isFound || object instanceof AscWord.ParaDrawing)
				isFound = this.addLockOf(object) || isFound;

			object = AscCommon.ScriptLocks.getParent(object);
		}
	};
	/**
	 * @returns {boolean} whether this is an object that is locked as a whole
	 */
	CScriptLocks.prototype.addLockOf = function(object)
	{
		const logicDocument = this.document;
		let locked = object;
		if (object instanceof AscWord.SectPr)
			locked = logicDocument;
		else if (object instanceof AscWord.CStyle)
			locked = this.made.has(object.GetId()) ? null : logicDocument.GetStyles();
		else if (object instanceof AscFormat.CTheme || object instanceof AscFormat.ClrMap)
			locked = logicDocument.DrawingObjects;
		else if (!object.Lock || object instanceof AscFormat.CGraphicObjectBase)
			return false; // In a text document a shape is locked by the drawing it is in

		this.addLock(locked);
		return true;
	};
	CScriptLocks.prototype.addLock = function(object)
	{
		if (object)
			this.addObject(object, object.Get_Id(), describe);
	};

	function describe(object)
	{
		const id = object.Get_Id();
		if (object instanceof AscWord.Paragraph)
			return {"type" : "paragraph", "id" : id, "text" : String(object.GetText() || "").trim().slice(0, MAX_TEXT)};
		if (object instanceof AscWord.CTable)
			return {"type" : "table", "id" : id};
		if (object instanceof AscWord.CBlockLevelSdt)
			return {"type" : "contentControl", "id" : id, "name" : object.GetAlias() || object.GetTag() || ""};
		if (object instanceof AscWord.ParaDrawing)
			return {"type" : "drawing", "id" : id, "name" : object.docPr && object.docPr.name || ""};
		if (object instanceof AscCommon.CComment)
			return {"type" : "comment", "id" : id};
		if (object instanceof AscWord.CStyles)
			return {"type" : "styles"};
		if (object instanceof AscWord.CNum || object instanceof AscWord.CAbstractNum)
			return {"type" : "numbering", "id" : id};
		return {"type" : object instanceof AscWord.CDocument ? "document" : "other"};
	}

	/**
	 * @returns {boolean} false while the changes of the former script wait for their locks
	 */
	function startScript(logicDocument)
	{
		if (logicDocument.CollaborativeEditing.isScriptWaiting)
			return false;

		// We always allow executing the builder script, even if this is a viewer and the script changes the content
		// At the end of the action, for the changes made, we check whether these changes may be kept
		logicDocument.StartAction(AscDFH.historydescription_BuilderScript);
		logicDocument.CheckActionLock(new CScriptLocks(logicDocument));
		return true;
	}
	/**
	 * @param callback {function(boolean, ?object)} whether the changes were kept, and if not what was locked
	 */
	function endScript(logicDocument, callback)
	{
		const scriptLocks = logicDocument.Action.ScriptLocks;
		const result      = logicDocument.FinalizeAction();
		if (!scriptLocks)
			callback(result);
		else if (result)
			scriptLocks.take(callback);
		else
			callback(false, scriptLocks.isAllowed ? scriptLocks.getRefusal() : undefined);
	}

	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].startScript = startScript;
	window['AscWord'].endScript   = endScript;
})(window);
