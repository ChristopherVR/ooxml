import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import type { ConditionalRule, DifferentialStyle } from '../model';
import { createConditionalFormatEvaluator } from '../layout/cf-evaluator';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

const RED: DifferentialStyle = {
	fill: { type: 'pattern', pattern: 'solid', bgColor: { rgb: 'FFFF0000' } },
};

describe('conditional-format round trip', () => {
	it('keeps stopIfTrue on every rule type and cfvo gte="0"', async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		for (let i = 0; i < 10; i++) putCell(sheet, i, 0, { value: i });
		const rules: ConditionalRule[] = [
			{ type: 'top10', rank: 3, style: RED, priority: 1, stopIfTrue: true },
			{ type: 'aboveAverage', style: RED, priority: 2, stopIfTrue: true },
			{ type: 'duplicateValues', style: RED, priority: 3, stopIfTrue: true },
			{ type: 'containsText', text: 'x', style: RED, priority: 4, stopIfTrue: true },
			{
				type: 'iconSet',
				iconSet: '3Arrows',
				thresholds: [
					{ type: 'percent', value: '0' },
					{ type: 'num', value: '4', gte: false },
					{ type: 'num', value: '7' },
				],
				priority: 5,
				stopIfTrue: true,
			},
		];
		sheet.conditionalFormats.push({
			ranges: [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }],
			rules,
		});
		const bytes = await saveXlsx(wb);
		const xml = await (
			await JSZip.loadAsync(bytes)
		)
			.file('xl/worksheets/sheet1.xml')!
			.async('string');
		expect(xml.match(/stopIfTrue="1"/g)).toHaveLength(5);
		expect(xml).toContain('<cfvo type="num" val="4" gte="0"/>');
		expect(xml).toContain('<cfvo type="num" val="7"/>');
		const back = await loadXlsx(bytes);
		const read = back.sheets[0]!.conditionalFormats.flatMap((f) => f.rules);
		expect(read.map((r) => r.stopIfTrue)).toEqual([true, true, true, true, true]);
		const icon = read.find((r) => r.type === 'iconSet');
		expect(icon?.type === 'iconSet' && icon.thresholds.map((t) => t.gte)).toEqual([
			undefined,
			false,
			undefined,
		]);
	});

	it('keeps the icon sets of Excel 2010 in the x14 extension', async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		const ranges = [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }];
		const stars: ConditionalRule = {
			type: 'iconSet',
			iconSet: '3Stars',
			thresholds: [
				{ type: 'percent', value: '0' },
				{ type: 'num', value: '4', gte: false },
				{ type: 'formula', value: '$C$1' },
			],
			priority: 1,
			reverse: true,
			showValue: false,
			stopIfTrue: true,
		};
		const boxes: ConditionalRule = {
			type: 'iconSet',
			iconSet: '5Boxes',
			thresholds: [0, 20, 40, 60, 80].map((n) => ({ type: 'percent', value: String(n) })),
			priority: 2,
		};
		sheet.conditionalFormats.push({ ranges, rules: [stars, boxes] });
		const sheetXml = async (bytes: Uint8Array) =>
			(await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');
		const bytes = await saveXlsx(wb);
		const xml = await sheetXml(bytes);
		expect(xml).not.toContain('<conditionalFormatting');
		expect(xml).toMatch(/<xm:f[^>]*>\$C\$1<\/xm:f>/);
		expect(xml).toMatch(/<xm:sqref[^>]*>A1:A10<\/xm:sqref>/);
		expect(xml.match(/<x14:iconSet /g)).toHaveLength(2);
		const back = await loadXlsx(bytes);
		expect(back.sheets[0]!.conditionalFormats).toEqual([
			{ ranges, rules: [stars] },
			{ ranges, rules: [boxes] },
		]);
		// A second save does not write them twice, and a deleted rule is gone.
		back.sheets[0]!.conditionalFormats.pop();
		const again = await loadXlsx(await saveXlsx(back));
		expect(again.sheets[0]!.conditionalFormats).toEqual([{ ranges, rules: [stars] }]);

		// Fewer icons than thresholds is no choice of icons: the rule stays as it was.
		const zip = await JSZip.loadAsync(bytes);
		const custom = xml
			.replace('iconSet="3Stars"', 'iconSet="3Stars" custom="1"')
			.replace(/(<xm:f>\$C\$1<\/xm:f><\/x14:cfvo>)/, '$1<x14:cfIcon iconSet="3Flags" iconId="0"/>');
		zip.file('xl/worksheets/sheet1.xml', custom);
		const kept = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		expect(kept.sheets[0]!.conditionalFormats).toEqual([{ ranges, rules: [boxes] }]);
		expect(await sheetXml(await saveXlsx(kept))).toContain('<x14:cfIcon iconSet="3Flags"');
	});

	it("reads, draws and writes icons of the user's own choice and a formula", async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		for (let i = 0; i < 3; i++) putCell(sheet, i, 0, { value: i });
		const ranges = [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }];
		const custom: ConditionalRule = {
			type: 'iconSet',
			iconSet: '3Arrows',
			thresholds: [0, 1, 2].map((n) => ({ type: 'num', value: String(n) })),
			icons: [{ set: '3Flags', index: 2 }, null, { set: '5Boxes', index: 4 }],
			formula: '$A1<2',
			priority: 1,
		};
		const below: ConditionalRule = {
			type: 'iconSet',
			iconSet: '3Signs',
			thresholds: [0, 1, 2].map((n) => ({ type: 'num', value: String(n) })),
			priority: 2,
		};
		sheet.conditionalFormats.push({ ranges, rules: [custom] }, { ranges, rules: [below] });
		const bytes = await saveXlsx(wb);
		const xml = await (
			await JSZip.loadAsync(bytes)
		)
			.file('xl/worksheets/sheet1.xml')!
			.async('string');
		expect(xml).toMatch(/<x14:cfRule [^>]*activePresent="1"/);
		expect(xml).toMatch(/<x14:iconSet [^>]*custom="1"/);
		expect(xml).toContain('<x14:cfIcon iconSet="NoIcons" iconId="0"/>');
		const back = await loadXlsx(bytes);
		expect(back.sheets[0]!.conditionalFormats.flatMap(({ rules }) => rules)).toEqual([
			below,
			custom,
		]);
		const cf = createConditionalFormatEvaluator(back, 0, (_formula, at) => at.row < 2);
		// No Cell Icon also holds back the rule below (cf-stop.test.ts); the formula lets that one
		// through.
		expect([0, 1, 2].map((row) => cf.at(row, 0)?.icon)).toEqual([
			{ set: '3Flags', index: 2 },
			undefined,
			{ set: '3Signs', index: 2 },
		]);
	});

	it('draws the icon rules of a PivotTable and leaves them as they are', async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		sheet.conditionalFormats.push({
			ranges: [{ start: { row: 0, col: 0 }, end: { row: 9, col: 0 } }],
			rules: [
				{
					type: 'iconSet',
					iconSet: '3Stars',
					thresholds: [0, 33, 67].map((n) => ({ type: 'percent', value: String(n) })),
					priority: 1,
				},
			],
		});
		const part = 'xl/worksheets/sheet1.xml';
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const xml = await zip.file(part)!.async('string');
		const pivot = xml.replace(/<x14:conditionalFormatting(?=[ >])/, '$& pivot="1"');
		expect(pivot).not.toBe(xml);
		zip.file(part, pivot);
		const back = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		expect(back.sheets[0]!.conditionalFormats).toEqual([]);
		putCell(back.sheets[0]!, 0, 0, { value: 1 });
		putCell(back.sheets[0]!, 9, 0, { value: 9 });
		const cf = createConditionalFormatEvaluator(back, 0, () => null);
		expect(cf.at(9, 0)?.icon).toEqual({ set: '3Stars', index: 2 });
		const saved = await JSZip.loadAsync(await saveXlsx(back));
		expect(await saved.file(part)!.async('string')).toMatch(
			/<x14:conditionalFormatting [^>]*pivot="1"/,
		);
	});

	it('keeps a sort by an icon of an Excel 2010 set in a compatibility choice', async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		for (let i = 0; i < 3; i++) putCell(sheet, i, 0, { value: i });
		const range = { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } };
		const sortState = {
			range,
			conditions: [
				{ ref: range, sortBy: 'icon' as const, iconSet: '5Boxes', iconId: 4 },
				{ ref: range, descending: true },
			],
		};
		sheet.sortState = sortState;
		const bytes = await saveXlsx(wb);
		const xml = await (
			await JSZip.loadAsync(bytes)
		)
			.file('xl/worksheets/sheet1.xml')!
			.async('string');
		expect(xml).toMatch(/<mc:Choice [^>]*Requires="x14"[^>]*><x14:sortCondition [^>]*"5Boxes"/);
		expect(xml).toMatch(/<mc:Fallback><sortCondition [^>]*"5Arrows"/);
		expect((await loadXlsx(bytes)).sheets[0]!.sortState).toEqual(sortState);
	});
});
