/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */
"use strict";

(function()
{
	/**
	 * Values from a file that the editor doesn't use, but that must be there again when the file is saved.
	 * The keys are given by the readers and writers of a format, the values are numbers or strings.
	 * An object is filled only while it is read. After that it never changes, so copies of properties can share it.
	 * @constructor
	 */
	function KeptValues()
	{
		this.Values = {};
	}
	KeptValues.prototype.Add = function(key, value)
	{
		this.Values[key] = value;
	};
	KeptValues.prototype.Get = function(key)
	{
		return this.Values[key];
	};
	KeptValues.prototype.GetKeys = function()
	{
		return Object.keys(this.Values);
	};
	KeptValues.prototype.Copy = function()
	{
		return this;
	};
	KeptValues.prototype.IsEqual = function(kept)
	{
		return KeptValues.IsEqual(this, kept);
	};
	KeptValues.prototype.Is_Equal = KeptValues.prototype.IsEqual;
	KeptValues.prototype.Write_ToBinary = function(writer)
	{
		writer.WriteString2(JSON.stringify(this.Values));
	};
	KeptValues.prototype.Read_FromBinary = function(reader)
	{
		this.Values = JSON.parse(reader.GetString2());
	};
	KeptValues.prototype.private_Filter = function(check)
	{
		const result = new KeptValues();
		this.GetKeys().forEach(key =>
		{
			if (check(key))
				result.Add(key, this.Values[key]);
		});
		return result.GetKeys().length ? result : undefined;
	};

	/**
	 * @param keys {string[]}
	 * @returns {KeptValues | undefined} undefined if nothing is left
	 */
	KeptValues.prototype.GetWithout = function(keys)
	{
		return this.private_Filter(key => -1 === keys.indexOf(key));
	};

	KeptValues.FromBinary = function(reader)
	{
		const kept = new KeptValues();
		kept.Read_FromBinary(reader);
		return kept;
	};
	/**
	 * For objects that may have no kept values
	 */
	KeptValues.WriteOptional = function(kept, writer)
	{
		writer.WriteBool(!!kept);
		if (kept)
			kept.Write_ToBinary(writer);
	};
	KeptValues.ReadOptional = function(reader)
	{
		return reader.GetBool() ? KeptValues.FromBinary(reader) : undefined;
	};
	KeptValues.GetFrom = function(kept, key)
	{
		return kept ? kept.Get(key) : undefined;
	};
	/**
	 * @returns {KeptValues | undefined} undefined if there are no values
	 */
	KeptValues.prototype.GetFilled = function()
	{
		return this.GetKeys().length ? this : undefined;
	};
	KeptValues.IsEqual = function(kept1, kept2)
	{
		if (kept1 === kept2)
			return true;
		if (!kept1 || !kept2)
			return !kept1 && !kept2;

		const keys = kept1.GetKeys();
		return keys.length === kept2.GetKeys().length && keys.every(key => kept1.Values[key] === kept2.Values[key]);
	};
	/**
	 * The values of kept2 replace the ones of kept1
	 */
	KeptValues.Merge = function(kept1, kept2)
	{
		if (!kept2 || kept1 === kept2)
			return kept1;
		if (!kept1)
			return kept2;

		const result = new KeptValues();
		Object.assign(result.Values, kept1.Values, kept2.Values);
		return result;
	};
	/**
	 * The values that both have
	 */
	KeptValues.GetCommon = function(kept1, kept2)
	{
		if (!kept1 || !kept2)
			return undefined;
		return kept1 === kept2 ? kept1 : kept1.private_Filter(key => kept1.Values[key] === kept2.Values[key]);
	};
	/**
	 * The values of kept1 that kept2 doesn't have
	 */
	KeptValues.GetDiff = function(kept1, kept2)
	{
		if (!kept1 || kept1 === kept2)
			return undefined;
		return kept2 ? kept1.private_Filter(key => kept1.Values[key] !== kept2.Values[key]) : kept1;
	};

	//------------------------------------------------------------------------------------------------------------------
	// Items of the binary format of Word documents
	//------------------------------------------------------------------------------------------------------------------
	const LenType = {Byte : 1, Long : 4, Variable : 6};
	const XML_TYPE = 200;

	/**
	 * Read an item that the editor doesn't use
	 * @param owner {object} properties with the field Kept
	 * @param types {object} the known types: {type : length type}
	 * @returns {boolean} false if there is no such type
	 */
	KeptValues.ReadItem = function(owner, types, stream, type, length)
	{
		if (undefined === types[type] && XML_TYPE !== type)
			return false;

		if (!owner.Kept)
			owner.Kept = new KeptValues();

		if (XML_TYPE === type)
		{
			// One child element that the format has no type for: <w:rPr><w:em w:val="dot"/></w:rPr>
			const xml  = stream.GetString2LE(length);
			const name = /^<[^>]*>\s*<([\w:]+)/.exec(xml);
			if (name)
				owner.Kept.Add("x" + name[1], xml);
		}
		else if (LenType.Byte === types[type])
			owner.Kept.Add("w" + type, stream.GetUChar());
		else if (LenType.Long === types[type])
			owner.Kept.Add("w" + type, stream.GetLongLE());
		else
			owner.Kept.Add("w" + type, KeptValues.ReadBytes(stream, length));

		return true;
	};
	/**
	 * @param skip {function(string): boolean} keys that must not be written
	 */
	KeptValues.WriteItems = function(kept, types, memory, skip)
	{
		KeptValues.private_WriteItems(kept, types, memory, true, skip);
	};
	/**
	 * For items that are written as type, length, value. The others are type, length type, value
	 */
	KeptValues.WriteItemsWithLength = function(kept, types, memory, skip)
	{
		KeptValues.private_WriteItems(kept, types, memory, false, skip);
	};
	KeptValues.private_WriteItems = function(kept, types, memory, isLenType, skip)
	{
		if (!kept)
			return;

		kept.GetKeys().forEach(key =>
		{
			if (skip && skip(key))
				return;

			const value = kept.Get(key);
			if ("x" === key.charAt(0))
			{
				memory.WriteByte(XML_TYPE);
				if (isLenType)
					memory.WriteByte(LenType.Variable);
				memory.WriteString2(value);
				return;
			}

			const type = "w" === key.charAt(0) ? parseInt(key.substring(1)) : -1;
			if (undefined === types[type])
				return;

			memory.WriteByte(type);
			if (isLenType)
				memory.WriteByte(types[type]);
			else if (LenType.Variable !== types[type])
				memory.WriteLong(LenType.Byte === types[type] ? 1 : 4);

			if (LenType.Byte === types[type])
				memory.WriteByte(value);
			else if (LenType.Long === types[type])
				memory.WriteLong(value);
			else
			{
				const bytes = AscCommon.Base64.decode(value);
				memory.WriteLong(bytes.length);
				KeptValues.WriteBytes(memory, bytes);
			}
		});
	};
	KeptValues.ReadBytes = function(stream, length)
	{
		const value = AscCommon.Base64.encode(stream.data, stream.cur, length);
		stream.Skip2(length);
		return value;
	};
	KeptValues.WriteBytes = function(memory, bytes)
	{
		for (let i = 0; i < bytes.length; ++i)
			memory.WriteByte(bytes[i]);
	};
	KeptValues.LenType = LenType;

	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].KeptValues = KeptValues;
})();
