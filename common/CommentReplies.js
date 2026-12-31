/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";
(function(window, undefined)
{
	/**
	 * The interface makes all replies of a comment anew when it changes one or adds one, and doesn't say which was which.
	 * What the file has for a reply (its id, its formatting, the people in it) needs that.
	 * @param {Array} oldReplies
	 * @param {Array} newReplies
	 * @param {function(Object) : {name : string, text : string, times : Array.<string>}} read
	 * @returns {Array} for each new reply the old one, or null
	 */
	function matchReplies(oldReplies, newReplies, read)
	{
		const free = oldReplies.map(reply => ({reply : reply, data : read(reply)}));
		const wanted = newReplies.map(read);
		const result = wanted.map(() => null);
		const match = function(isSame)
		{
			wanted.forEach((data, index) =>
			{
				if (result[index])
					return;
				const pos = free.findIndex(old => old.data.name === data.name && isSame(old.data, data));
				if (-1 !== pos)
					result[index] = free.splice(pos, 1)[0].reply;
			});
		};
		const isSameText = (old, data) => old.text === data.text;
		const isSameTime = (old, data) => old.times.some(time => time && data.times.includes(time));

		match((old, data) => isSameText(old, data) && isSameTime(old, data));
		match(isSameText);
		match(isSameTime); // The text was changed
		return result;
	}

	//--------------------------------------------------------export----------------------------------------------------
	window['AscCommon'] = window['AscCommon'] || {};
	window['AscCommon'].matchReplies = matchReplies;
})(window);
