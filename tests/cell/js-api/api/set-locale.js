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

	// An open editor reads what a person types in the form of the region
	function inDanishRegion(check) {
		const info = AscCommonExcel.oFormulaLocaleInfo;
		const before = {locale: AscCommon.g_oDefaultCultureInfo.LCID, parse: info.Parse, separators: info.DigitSep};
		info.Parse = info.DigitSep = true;
		AscCommon.setCurrentCultureInfo(1030);
		AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
		try {
			AscTest.JsApi.AddSheet("Region");
			check(AscTest.JsApi.GetSheet("Region"));
		} finally {
			info.Parse = before.parse;
			info.DigitSep = before.separators;
			AscCommon.setCurrentCultureInfo(before.locale);
			AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
			AscTest.JsApi.GetSheet("Region").Delete();
		}
	}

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
		inDanishRegion(function (sheet) {
			const range = sheet.GetRange("A1");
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
		});
	});

	const LOOKUP = "VLOOKUP($A$1,$B$1:$C$3,2,0)";

	QUnit.test("Rules and validations of a script do not depend on the region", function (assert) {
		inDanishRegion(function (sheet) {
			let row = 1;
			const validate = function (type, one, two, expected, read) {
				const validation = sheet.GetRange("E" + row++).GetValidation();
				validation.Add(type, "xlValidAlertStop", "xlBetween", one, two);
				const elems = sheet.worksheet.dataValidations.elems;
				assert.strictEqual(elems[elems.length - 1].formula1.text, expected, "Validation " + one);
				assert.strictEqual(validation.GetFormula1(), read, "Validation " + one + ", read");
			};
			validate("xlValidateDecimal", 1.5, 2.5, "1.5", "1.5");
			validate("xlValidateDecimal", "1.5", "2.5", "1.5", "1.5");
			validate("xlValidateDecimal", "1,5", "2,5", "1.5", "1.5");
			validate("xlValidateDecimal", "=SUM(1.5,2)", "=9", "SUM(1.5,2)", "=SUM(1.5,2)");
			validate("xlValidateDecimal", "=SUM(1,5;2)", "=9", "SUM(1.5,2)", "=SUM(1.5,2)");
			validate("xlValidateList", "1.5,2.5", undefined, "\"1.5,2.5\"", "1.5,2.5");
			validate("xlValidateList", "a;b", undefined, "\"a,b\"", "a,b");
			validate("xlValidateCustom", "=ROUND(E1,2)>1", undefined, "ROUND(E1,2)>1", "=ROUND(E1,2)>1");

			const conditions = sheet.GetRange("C1:C5").GetFormatConditions();
			const add = function (type, one, expected) {
				const condition = conditions.Add(type, "xlEqual", one);
				assert.strictEqual(condition.GetFormula1(), expected, "Rule " + one);
				return condition;
			};
			add("xlCellValue", 1.5, "1.5");
			add("xlCellValue", "1,5", "1.5");
			add("xlExpression", "=SUM(1,5;2)>1", "SUM(1.5,2)>1");
			add("xlCellValue", sheet.GetRange("B2"), "$B$2");
			const condition = add("xlExpression", "=" + LOOKUP + "=1", LOOKUP + "=1");
			const getSaved = function () { return sheet.worksheet.getCFRuleById(condition.rule.id).aRuleElements[0].Text; };
			condition.SetFirstPriority();
			assert.strictEqual(getSaved(), LOOKUP + "=1", "Another priority");
			condition.SetFillColor(AscTest.JsApi.CreateColorFromRGB(255, 0, 0));
			assert.strictEqual(getSaved(), LOOKUP + "=1", "Another color");
			condition.Modify("xlExpression", undefined, "=" + LOOKUP + "=2.5");
			assert.strictEqual(getSaved(), LOOKUP + "=2.5", "Modified");
		});
	});

	QUnit.test("Rules and validations of a dialog are in the form of the region", function (assert) {
		inDanishRegion(function (sheet) {
			const ws = sheet.worksheet;
			// typed, saved, shown again
			const cases = [
				["1,5", "1.5", "1,5"], ["-0,25", "-0.25", "-0,25"], ["12", "12", "12"], ["=SUM(1,5;2)", "SUM(1.5,2)", "=SUM(1,5;2)"],
				["=VLOOKUP($A$1;$B$1:$C$3;2;0)", LOOKUP, "=VLOOKUP($A$1;$B$1:$C$3;2;0)"]
			];
			const save = function (type, element) {
				const rule = new AscCommonExcel.CConditionalFormattingRule();
				rule.asc_setType(type);
				rule.ranges = [new Asc.Range(2, 0, 2, 4)];
				element(rule);
				ws.setCFRule(rule);
				const shown = ws.getCFRuleById(rule.id).clone();
				shown.recalcInterfaceFormula(ws, true);
				return [ws.getCFRuleById(rule.id).aRuleElements[0], shown];
			};
			cases.forEach(function (item) {
				const values = save(Asc.ECfType.cellIs, function (rule) { rule.asc_setValue1(item[0]); });
				assert.strictEqual(values[0].Text, item[1], "Rule " + item[0]);
				assert.strictEqual(values[1].asc_getValue1().replace(/^=/, ""), item[2].replace(/^=/, ""), "Rule " + item[0] + ", shown");

				const scale = save(Asc.ECfType.colorScale, function (rule) {
					const element = new AscCommonExcel.CColorScale(), value = new AscCommonExcel.CConditionalFormatValueObject();
					value.asc_setType(AscCommonExcel.ECfvoType.Formula);
					value.asc_setVal(item[0]);
					element.aCFVOs = [value];
					rule.aRuleElements = [element];
				});
				assert.strictEqual(scale[0].aCFVOs[0].Val, item[1], "Color scale " + item[0]);
				assert.strictEqual(scale[1].aRuleElements[0].aCFVOs[0].asc_getVal(), item[2], "Color scale " + item[0] + ", shown");
				assert.strictEqual(AscCommonExcel.isValidDataRefCf(Asc.ECfType.colorScale, [[item[0], AscCommonExcel.ECfvoType.Formula]]), undefined, "Color scale " + item[0] + ", accepted");

				const validation = new AscCommonExcel.CDataValidation();
				validation.type = Asc.EDataValidationType.Decimal;
				validation.formula1 = new Asc.CDataFormula(item[0]);
				ws.selectionRange.assign2(new Asc.Range(4, 0, 4, 2));
				ws.setDataValidationProps(validation);
				const shown = ws.getDataValidationProps();
				assert.strictEqual(ws.dataValidations.elems[0].formula1.text, item[1], "Validation " + item[0]);
				assert.strictEqual(shown.formula1.text, item[2], "Validation " + item[0] + ", shown");
			});
			assert.deepEqual(["1,5", "=SUM(1,5;2)", "abc"].map(function (text) {
				return ws.workbook.oApi.asc_checkDataRange(Asc.c_oAscSelectionDialogType.DataValidation, text, true, undefined, Asc.EDataValidationType.Decimal);
			}), [Asc.c_oAscError.ID.No, Asc.c_oAscError.ID.No, Asc.c_oAscError.ID.DataValidateInvalid], "Accepted in a validation");
			const limits = new AscCommonExcel.CDataValidation();
			limits.type = Asc.EDataValidationType.Decimal;
			limits.formula1 = new Asc.CDataFormula("2,5");
			limits.formula2 = new Asc.CDataFormula("1,5");
			assert.strictEqual(limits.asc_checkValid(), Asc.c_oAscError.ID.DataValidateMinGreaterMax, "The smaller one first");
		});
	});
});
