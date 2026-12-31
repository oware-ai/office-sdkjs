/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * A script (a macro or a command of a plugin) changes the document first. When it ends, what it changed is compared with
 * what others hold. If they hold any of it, everything the script did is undone and its caller is told what was locked.
 */
(function (window) {
	const PARENTS = ["group", "Paragraph", "ParaMath", "Row", "Table", "Parent", "parent"];
	/**
	 * What an object is a part of: a run of its paragraph, a cell of its row, a line of its shape
	 */
	function getParent(object) {
		const key = PARENTS.find(function (name) { return object[name] && "object" === typeof object[name]; });
		return key ? object[key] : object.GetParent ? object.GetParent() : null;
	}
	/**
	 * The drawing on the sheet or slide that an object belongs to: a shape, a part of it, or its text
	 * @returns {?object} The outermost group for an object in a group
	 */
	function getDrawingOf(object) {
		let drawing = null;
		const seen = new Set();
		while (object && "object" === typeof object && !seen.has(object)) {
			seen.add(object);
			if (AscFormat.CGraphicObjectBase && object instanceof AscFormat.CGraphicObjectBase)
				drawing = object;
			object = getParent(object);
		}
		return drawing;
	}

	/**
	 * What the caller of a script is told when the script was refused
	 * @param {object[]} locked Each with its type, what it is, and the name of the person who holds it if known
	 */
	function getRefusal(locked) {
		return {"error": "locked", "locked": locked};
	}
	function getUserName(api, userId) {
		return userId && api.CoAuthoringApi && api.CoAuthoringApi.getParticipantName(userId) || "";
	}

	/**
	 * The changes of one script in a document or a presentation. Each editor tells in addChange what is locked for a change
	 * @param {object} logicDocument
	 * @param {object} editing the co-editing of the editor
	 * @constructor
	 */
	function CScriptLocksBase(logicDocument, editing) {
		this.document   = logicDocument;
		this.editing    = editing;
		this.history    = AscCommon.History;
		this.pointCount = 0;
		this.lastPoint  = null;
		// What is locked: the object with its Lock -> how the server and the caller of the script know it
		this.objects    = new Map();
		// What is not locked, but must not be locked by others
		this.checked    = new Map();
		// What the script made itself is not known to others
		this.made       = new Set();
	}
	CScriptLocksBase.prototype.addChange = function (change) {};
	/**
	 * Collect what the script changed
	 * @param {number} pointCount the number of history points the script made
	 */
	CScriptLocksBase.prototype.collect = function (pointCount) {
		const history = this.history;
		this.pointCount = pointCount;
		this.lastPoint  = history.Points[history.Index];

		const changes = [];
		for (let index = history.Index - pointCount + 1; index <= history.Index; ++index)
			history.Points[index].Items.forEach(function (item) { changes.push(item.Data); });

		changes.forEach(function (change) {
			if (AscDFH.historyitem_TableId_Add === change.Type)
				this.made.add(change.Id);
		}, this);
		changes.forEach(function (change) {
			if (AscDFH.historyitem_TableId_Add !== change.Type && !change.IsDescriptionChange())
				this.addChange(change);
		}, this);
	};
	/**
	 * @param {object} object
	 * @param {*} request how the server knows the object
	 * @param {function} describe how the caller of the script knows it. Called when the changes are undone
	 * @param {boolean} [isOnlyChecked] others may not hold it, but it is not locked
	 */
	CScriptLocksBase.prototype.addObject = function (object, request, describe, isOnlyChecked) {
		if (object && object.Lock && !this.made.has(object.Get_Id()))
			(isOnlyChecked ? this.checked : this.objects).set(object, {request: request, describe: describe});
	};
	/** @returns {boolean} whether another person holds a part of it */
	CScriptLocksBase.prototype.isLocked = function () {
		return this.editing.getCollaborativeEditing() && 0 !== this.getLocked().length;
	};
	CScriptLocksBase.prototype.getLocked = function () {
		return Array.from(new Map([...this.checked, ...this.objects])).filter(function (entry) { return entry[0].Lock.Is_Locked(); });
	};
	CScriptLocksBase.prototype.getRefusal = function () {
		const api = Asc.editor;
		return getRefusal(this.getLocked().map(function (entry) {
			return Object.assign(entry[1].describe(entry[0]), {"user": getUserName(api, entry[0].Lock.Get_UserId())});
		}));
	};
	/**
	 * Take the locks
	 * @param {function(boolean, ?object)} callback whether the changes were kept, and if not what was locked
	 */
	CScriptLocksBase.prototype.take = function (callback) {
		const _t = this, api = Asc.editor, editing = this.editing, objects = [], requests = [];
		this.objects.forEach(function (info, object) {
			if (AscCommon.c_oAscLockTypes.kLockTypeMine !== object.Lock.Get_Type()) {
				objects.push(object);
				requests.push(info.request);
			}
		});
		const lockByMe = function () {
			objects.forEach(function (object) {
				object.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeMine);
				editing.Add_Unlock2(object);
			});
		};

		if (!requests.length || !editing.canSendChanges()) {
			callback(true);
			return;
		}
		if (!editing.getCollaborativeEditing()) {
			api.CoAuthoringApi.askLock(requests, function () {});
			lockByMe();
			callback(true);
			return;
		}

		const onAnswer = function (result) {
			// As in OnCallback_AskLock: nothing can be undone in the middle of a long action
			if (false == api.checkLongActionCallback(onAnswer, result))
				return;

			editing.isScriptWaiting = false;
			editing.Set_GlobalLock(false);
			if (result["error"]) {
				_t.undo();
				callback(false, _t.getRefusal());
				return;
			}
			if (result["lock"])
				lockByMe();
			callback(true);
		};
		// No other script runs until then
		editing.isScriptWaiting = true;
		editing.Set_GlobalLock(true);
		api.CoAuthoringApi.askLock(requests, onAnswer);
	};
	CScriptLocksBase.prototype.undo = function () {
		const history = this.history;
		if (this.lastPoint !== history.Points[history.Index])
			return;

		for (let index = 0; index < this.pointCount; ++index)
			this.document.Document_Undo();
		history.Clear_Redo();
	};

	window['AscCommon'] = window['AscCommon'] || {};
	window['AscCommon'].CScriptLocksBase = CScriptLocksBase;
	window['AscCommon'].ScriptLocks = {
		getParent: getParent,
		getDrawingOf: getDrawingOf,
		getRefusal: getRefusal,
		getUserName: getUserName
	};
})(window);
