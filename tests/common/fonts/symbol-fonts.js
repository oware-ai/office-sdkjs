/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

$(function () {
	const app = AscFonts.g_fontApplication;

	function show(font, code, pickedFont) {
		return app.GetReplaceGlyph(code, app.CheckReplaceGlyphsMap(font, {Name : pickedFont}));
	}

	QUnit.module("Symbol fonts");

	QUnit.test("Signs of a missing symbol font become the characters of the font that replaces it", function (assert) {
		assert.strictEqual(show("Symbol", 0x61, "OpenSymbol"), 0x03B1, "alpha");
		assert.strictEqual(show("Symbol", 0xF061, "OpenSymbol"), 0x03B1, "alpha as Word writes it");
		assert.strictEqual(show("Symbol", 0xF0B7, "OpenSymbol"), 0xE12C, "the bullet has its own sign in OpenSymbol");
		assert.strictEqual(show("Symbol", 0xF0B7, "Arial"), 0x2022, "and is an ordinary bullet in other fonts");
		assert.strictEqual(show("Wingdings", 0xFE, "OpenSymbol"), 0xE4C4, "ticked box");
		assert.strictEqual(show("Wingdings", 0xFE, "Symbola"), 0x1F5F9, "ticked box in another font");
		assert.strictEqual(show("Wingdings", 0x78, "OpenSymbol"), 0x2327, "a sign that OpenSymbol draws differently");
		assert.strictEqual(show("Wingdings", 0x4D, "OpenSymbol"), 0x1F4A3, "a sign that OpenSymbol does not have");
		assert.strictEqual(show("Wingdings 2", 0x52, "Symbola"), 0x2611);
		assert.strictEqual(show("Webdings", 0x61, "Symbola"), 0x2714);
		assert.strictEqual(show("Symbol", 0x2264, "OpenSymbol"), 0x2264, "a Unicode character stays");
		assert.strictEqual(show("Symbol", 0x20, "OpenSymbol"), 0x20, "a space stays");
	});

	QUnit.test("An installed symbol font keeps its codes", function (assert) {
		assert.strictEqual(show("Symbol", 0xF061, "Symbol"), 0x61);
		assert.strictEqual(app.CheckReplaceGlyphsMap("Wingdings", {Name : "Wingdings"}), null);
		assert.strictEqual(app.CheckReplaceGlyphsMap("Arial", {Name : "Liberation Sans"}), null);
	});

	QUnit.test("Every sign of the rarer fonts comes from the font that has them all", function (assert) {
		const dictionary = app.g_fontDictionary;
		["Wingdings 2", "Wingdings 3", "Webdings"].forEach(function (name) {
			assert.true(dictionary.CheckLikeFonts("Symbola", name), name);
		});
	});

	QUnit.test("Only signs that need another font ask for one", function (assert) {
		const picker = AscFonts.FontPickerByCharacter;
		const getFontInfoName = app.GetFontInfoName;
		const getFontBySymbol = picker.getFontBySymbol;
		const addFont = picker.addFont;
		let otherFont = "";
		let asked = [];
		app.GetFontInfoName = function (name, info) {
			if (info) {
				info.Name = "OpenSymbol";
				info.Replace = app.CheckReplaceGlyphsMap(name, info);
			}
			return "Webdings" === name ? otherFont : "OpenSymbol";
		};
		picker.getFontBySymbol = function (code) {
			asked.push(code);
		};
		picker.addFont = function (name) {
			asked.push(name);
		};
		try {
			AscFonts.checkSymbolFontText("Wingdings", "\u00FE\uF0A7\u00FC ");
			AscFonts.checkSymbolFontText("Symbol", "abc\uF0B7");
			AscFonts.checkSymbolFontText("Arial", "MMM");
			AscFonts.checkSymbolFontText("Wingdings", null);
			assert.deepEqual(asked, [], "ticks, bullets and Greek are in OpenSymbol");
			AscFonts.checkSymbolFontText("Wingdings", "\uF04D");
			assert.deepEqual(asked, [0x1F4A3]);
			asked = [];
			otherFont = "Symbola";
			AscFonts.checkSymbolFontText("Wingdings", "\uF04D");
			assert.deepEqual(asked, ["Symbola"], "the font with all signs is better than any font");
			asked = [];
			AscFonts.checkChosenSymbolFont("Symbol");
			AscFonts.checkChosenSymbolFont("Arial");
			assert.deepEqual(asked, [], "OpenSymbol has all signs of Symbol");
			AscFonts.checkChosenSymbolFont("Wingdings");
			assert.strictEqual(asked[0], "Symbola", "ready for typing any sign of Wingdings");
			assert.strictEqual(AscFonts.getFontForSign("OpenSymbol", 0x1F4A3), "Symbola", "and is used to draw it");
			asked = [];
			AscFonts.getFontForSign("OpenSymbol", 0x4E00);
			AscFonts.getFontForSign("Arial", 0x1F4A3);
			assert.deepEqual(asked, [0x4E00, 0x1F4A3], "other text is shown as before");
			otherFont = "";

			asked = [];
			const strings = new AscCommonExcel.CSharedStrings();
			strings.all = ["M", [{text : "M"}]];
			strings.checkSymbolFonts({"Arial" : 1});
			assert.deepEqual(asked, [], "a workbook without symbol fonts needs none");
			strings.checkSymbolFonts({"Wingdings" : 1});
			assert.deepEqual(asked, [0x1F4A3], "cells");
		} finally {
			app.GetFontInfoName = getFontInfoName;
			picker.getFontBySymbol = getFontBySymbol;
			picker.addFont = addFont;
		}
	});
});
