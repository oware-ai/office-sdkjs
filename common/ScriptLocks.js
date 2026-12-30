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
			object = object.group || object.Paragraph || object.Parent || object.parent;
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

	window['AscCommon'] = window['AscCommon'] || {};
	window['AscCommon'].ScriptLocks = {
		getDrawingOf: getDrawingOf,
		getRefusal: getRefusal,
		getUserName: getUserName
	};
})(window);
