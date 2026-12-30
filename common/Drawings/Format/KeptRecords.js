/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */
"use strict";

(function(window)
{
	// Parts of a drawing or a slide that the editor doesn't use, see KeepRecord in BinaryPPTYLoader. When something is
	// copied they go with it. The server saves what is in the history, so it has to be there too. It isn't a browser:
	// things like TextDecoder don't exist there.

	const IMAGE_NAME = 255; // the picture that stands for the records of an image

	// Slides, layouts and masters have them in their content
	function getTarget(owner)
	{
		return owner.cSld || owner;
	}
	function encode(target)
	{
		const records = (target.keptRecords || []).slice();
		if (target.keptImage)
			records.push({type : IMAGE_NAME, data : AscCommon.Utf8.encode(target.keptImage)});

		const size   = records.reduce((sum, record) => sum + 5 + record.data.length, 0);
		const result = new Uint8Array(size);
		const view   = new DataView(result.buffer);
		let pos = 0;
		records.forEach(record =>
		{
			result[pos] = record.type;
			view.setUint32(pos + 1, record.data.length, true);
			result.set(record.data, pos + 5);
			pos += 5 + record.data.length;
		});
		return result;
	}
	function decode(target, data)
	{
		const view = new DataView(data.buffer, data.byteOffset, data.length);
		target.keptRecords = undefined;
		target.keptImage   = undefined;
		for (let pos = 0; pos + 5 <= data.length;)
		{
			const type  = data[pos];
			const end   = pos + 5 + view.getUint32(pos + 1, true);
			const value = data.slice(pos + 5, end);
			if (IMAGE_NAME === type)
				target.keptImage = AscCommon.UTF8ArrayToString(value, 0, value.length);
			else
				(target.keptRecords = target.keptRecords || []).push({type : type, data : value});
			pos = end;
		}
	}

	// Table cells have more kinds of text directions and alignments in a file than in the editor
	function getCellTextDirection(vert)
	{
		const direction = Asc.c_oAscCellTextDirection;
		switch (vert)
		{
			case 0: // eaVert
			case 2: // mongolianVert
			case 3: // vert
			case 6: // wordArtVertRtl
				return direction.TBRL;
			case 4: // vert270
			case 5: // wordArtVert
				return direction.BTLR;
		}
		return direction.LRTB;
	}
	function getCellVAlign(anchor)
	{
		switch (anchor)
		{
			case 0: return vertalignjc_Bottom;
			case 1: // ctr
			case 2: // dist
			case 3: // just
				return vertalignjc_Center;
			case 4: return vertalignjc_Top;
		}
		return undefined;
	}

	function createChange(base, type)
	{
		function Change(owner, oldPart, newPart, color)
		{
			base.call(this, owner, oldPart, newPart, type, color);
		}
		Change.prototype = Object.create(base.prototype);
		Change.prototype.constructor = Change;
		Change.prototype.setBinaryDataToClass = function(data)
		{
			this.data = data;
		};
		// The base fills the data after it has given it to the class
		["Undo", "Redo"].forEach(name =>
		{
			Change.prototype[name] = function()
			{
				base.prototype[name].call(this);
				if (!this.data)
					return;
				decode(getTarget(this.Class), this.data);
				delete this.data;
			};
		});
		AscDFH.changesFactory[type] = Change;
		return Change;
	}

	const changes = {};
	[
		AscDFH.historyitem_type_CNvPr,
		AscDFH.historyitem_type_NvPr,
		AscDFH.historyitem_type_SpPr,
		AscDFH.historyitem_type_ImageShape,
		AscDFH.historyitem_type_OleObject,
		AscDFH.historyitem_type_Slide,
		AscDFH.historyitem_type_SlideLayout,
		AscDFH.historyitem_type_SlideMaster
	].forEach(type =>
	{
		changes[type] = [
			createChange(AscDFH.CChangesStartBinaryData, type | 101),
			createChange(AscDFH.CChangesPartBinaryData, type | 102),
			createChange(AscDFH.CChangesEndBinaryData, type | 103)
		];
	});

	/**
	 * @param owner {object} a part of a drawing, an image, a slide, a layout or a master
	 * @param records {?{type : number, data : Uint8Array}[]}
	 * @param image {string=} the picture that stands for the records
	 */
	function setKeptRecords(owner, records, image)
	{
		const target = getTarget(owner);
		if (!target.keptRecords && !(records && records.length))
			return;

		const classes = owner.getObjectType ? changes[owner.getObjectType()] : undefined;
		const isSaved = classes && AscCommon.History.CanAddChanges();
		const old     = isSaved ? encode(target) : null;
		target.keptRecords = records && records.length ? records.slice() : undefined;
		target.keptImage   = image;
		if (isSaved)
			AscDFH.addBinaryDataToHistory(owner, old, encode(target), classes[0], classes[1], classes[2]);
	}

	AscFormat.setKeptRecords = setKeptRecords;
	AscFormat.getCellTextDirection = getCellTextDirection;
	AscFormat.getCellVAlign = getCellVAlign;
})(window);
