/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

$(function ()
{
	QUnit.module("Test the Api.SetLocale method");

	QUnit.test("SetLocale", function (assert) {
		const originalLocale = AscTest.JsApi.GetLocale();

		// 1033 = en-US, 1049 = ru-RU
		const testLocale = (originalLocale === 1033) ? 1049 : 1033;

		assert.strictEqual(AscTest.JsApi.SetLocale(testLocale), true, "SetLocale returns true on success");
		assert.strictEqual(AscTest.JsApi.GetLocale(), testLocale, "Locale is changed to " + testLocale);

		AscTest.JsApi.SetLocale(originalLocale);
		assert.strictEqual(AscTest.JsApi.GetLocale(), originalLocale, "Locale is restored to original " + originalLocale);
	});

	QUnit.test("Values and formulas of a script do not depend on the region", function (assert) {
		const info = AscCommonExcel.oFormulaLocaleInfo;
		const before = {locale: AscCommon.g_oDefaultCultureInfo.LCID, parse: info.Parse, separators: info.DigitSep};
		// An open editor reads what a person types in the form of the region
		info.Parse = info.DigitSep = true;
		AscCommon.setCurrentCultureInfo(1030);
		AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
		try {
			AscTest.JsApi.AddSheet("Region");
			const range = AscTest.JsApi.GetSheet("Region").GetRange("A1");
			[
				[1.5, 1.5], ["1.5", 1.5], ["-2.5", -2.5], [1234567.891, 1234567.891], [1.234, 1.234], [1e-7, 1e-7], ["1.5%", 0.015]
			].forEach(function (item) {
				range.Clear();
				assert.strictEqual(range.SetValue(item[0]), true, "SetValue " + item[0]);
				assert.strictEqual(range.GetValue(), item[1], item[0] + " is a number");
			});
			["=SUM(1.5,2)", "=SUM({1.5,2;3,4})", "=LEN(\"a;b\")", "=IF(1>0,\"a\",\"b\")", "=1.5+1"].forEach(function (formula) {
				range.Clear();
				range.SetValue(formula);
				assert.strictEqual(range.GetFormula(), formula, formula + " with SetValue");
				range.Clear();
				range.SetFormulaArray(formula);
				assert.strictEqual(range.GetFormula(), formula, formula + " with SetFormulaArray");
			});
			range.Clear();
			range.SetValue("=SUM(1,5;2)");
			assert.strictEqual(range.GetFormula(), "=SUM(1.5,2)", "the form of the region still works");
			range.SetValue("1,5");
			assert.strictEqual(range.GetValue(), 1.5, "so does its number");

			range.range.setValue("1,25");
			assert.strictEqual(range.GetValue(), 1.25, "a person types in the form of the region");
			range.range.setValue("=SUM(1,25;2)");
			assert.strictEqual(range.GetFormula(), "=SUM(1.25,2)", "also in formulas");
		} finally {
			info.Parse = before.parse;
			info.DigitSep = before.separators;
			AscCommon.setCurrentCultureInfo(before.locale);
			AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
			AscTest.JsApi.GetSheet("Region").Delete();
		}
	});
});
