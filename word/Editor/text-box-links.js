/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function()
{
	// The text of a text box can go on in other ones: the first has a number (seq 0), and the next ones refer to it.
	// The editor shows all of the text in the first one, and only keeps the links in shape.textBoxLink = {id, seq}.

	function collect(graphicObject, links)
	{
		if (!graphicObject)
			return;

		if (graphicObject.textBoxLink)
			links.push({shape : graphicObject, id : graphicObject.textBoxLink.id, seq : graphicObject.textBoxLink.seq});

		(graphicObject.spTree || []).forEach(child => collect(child, links));
	}
	/**
	 * Links that can be saved. When a text box has been deleted, or has got a text of its own, those after it are ordinary ones
	 * @param logicDocument {AscWord.Document}
	 * @returns {Map<object, {id : number, seq : number}>}
	 */
	function getTextBoxLinks(logicDocument)
	{
		const links = [];
		logicDocument.GetAllDrawingObjects().forEach(drawing => collect(drawing.GraphicObj, links));

		const chains = new Map();
		links.sort((a, b) => a.seq - b.seq).forEach(link =>
		{
			const chain = chains.get(link.id) || [];
			const isNext = link.seq === chain.length && !!link.shape.textBoxContent === (0 === link.seq);
			if (isNext)
				chain.push(link);
			chains.set(link.id, chain);
		});

		const result = new Map();
		chains.forEach((chain, id) =>
		{
			if (chain.length > 1)
				chain.forEach(link => result.set(link.shape, {id : id, seq : link.seq}));
		});
		return result;
	}

	AscWord.getTextBoxLinks = getTextBoxLinks;
})();
