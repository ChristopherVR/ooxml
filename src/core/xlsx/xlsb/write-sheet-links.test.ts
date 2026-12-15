import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { loadWorkbook, saveWorkbook } from '../load';
import { RT } from './ids';
import { readRecords } from './records';
import { part, record, u32 } from './records-fixtures';
import { formulaSheetIndexes } from './source';
import { readBook } from './workbook';

const main = 'xl/workbook.bin';
const options = { fileName: 'copy.xlsb' };
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/xlsb/${name}.xlsb`, import.meta.url));
async function mainPart(input: Uint8Array) {
	return (await JSZip.loadAsync(input)).file(main)!.async('uint8array');
}

it('appends local Xti entries once per sheet or span, preserving old slots and calculation settings', async () => {
	const book = await loadWorkbook(fixture('linked-formulas'), options);
	const sheet = book.sheets[0]!;
	book.calcMode = 'manual';
	putCell(sheet, 0, 0, { formula: 'SUM(Feb:Mar!$B$2:$B$3)+Jan!$B$4', value: 28 });
	putCell(sheet, 1, 0, { formula: 'ROUND(Feb!$B$3,2)', value: 6 });
	putCell(sheet, 2, 0, { formula: 'Mar!B4+feb!B3', value: 16 });
	for (const copy of [await saveWorkbook(book, 'xlsb'), await saveWorkbook(book, 'xlsb')]) {
		const { links, xti } = readBook(await mainPart(copy), main, 1000);
		expect(links).toEqual(['self']);
		expect(xti).toEqual([
			{ link: 0, first: 1, last: 1 },
			{ link: 0, first: 1, last: 3 },
			{ link: 0, first: 2, last: 3 },
			{ link: 0, first: 2, last: 2 },
			{ link: 0, first: 3, last: 3 },
		]);
		const reopened = await loadWorkbook(copy, options);
		expect(reopened.calcMode).toBe('manual');
		const summary = reopened.sheets[0]!;
		expect(getCell(summary, 0, 0)?.formula).toBe('SUM(Feb:Mar!$B$2:$B$3)+Jan!$B$4');
		expect(getCell(summary, 1, 0)?.formula).toBe('ROUND(Feb!$B$3,2)');
		expect(getCell(summary, 2, 0)).toMatchObject({ formula: 'Mar!B4+Feb!B3', value: 16 });
		expect(getCell(summary, 3, 2)?.value).toBe('Unchanged');
	}
});

/** Insert an optional workbook block immediately after BrtEndBundleShs. */
async function plainBook(...extra: number[][]) {
	const zip = await JSZip.loadAsync(fixture('standard-row-30'));
	const records = readRecords(await zip.file(main)!.async('uint8array'), main, 1000);
	const bytes = records.flatMap(({ type, data }) => {
		const original = record(type, [...data]);
		return type === RT.endBundleShs ? [original, ...extra] : [original];
	});
	zip.file(main, part(...bytes));
	const book = await loadWorkbook(await zip.generateAsync({ type: 'uint8array' }), options);
	putCell(book.sheets[0]!, 1, 0, { formula: 'Sheet1!B65+1', value: 1 });
	return book;
}

it('creates the first EXTERNALS block after optional function groups', async () => {
	const book = await plainBook(record(RT.beginFnGroup, u32(0)), record(RT.endFnGroup));
	const saved = await saveWorkbook(book, 'xlsb');
	const bytes = await mainPart(saved);
	const types = readRecords(bytes, main, 1000).map(({ type }) => type);
	const pos = types.indexOf(RT.endFnGroup) + 1;
	expect(types.slice(pos, pos + 5)).toEqual([
		RT.beginExternals,
		RT.supSelf,
		RT.externSheet,
		RT.endExternals,
		RT.calcProp,
	]);
	expect(readBook(bytes, main, 1000).xti).toEqual([{ link: 0, first: 0, last: 0 }]);
	const reopened = await loadWorkbook(saved, options);
	expect(getCell(reopened.sheets[0]!, 1, 0)?.formula).toBe('Sheet1!B65+1');
	// Excel 16 bases the second index block on the row header for A65.
	expect(getCell(reopened.sheets[0]!, 64, 0)?.value).toBe('A65');
	expect(getCell(reopened.sheets[0]!, 65, 0)?.value).toBe('A66');
});

it('appends a self link without taking ownership of a different supporting link', async () => {
	const book = await plainBook(
		record(RT.beginExternals),
		record(RT.supSame),
		record(RT.externSheet, u32(1), u32(0), u32(-2), u32(-2)),
		record(RT.endExternals),
	);
	const saved = await saveWorkbook(book, 'xlsb');
	const { links, xti } = readBook(await mainPart(saved), main, 1000);
	expect(links).toEqual(['same', 'self']);
	expect(xti).toEqual([
		{ link: 0, first: -2, last: -2 },
		{ link: 1, first: 0, last: 0 },
	]);
});

it('rejects an ambiguous table before committing link allocations', async () => {
	const book = await plainBook(
		record(RT.beginExternals),
		record(RT.supSelf),
		record(RT.supSelf),
		record(RT.externSheet, u32(0)),
		record(RT.endExternals),
	);
	await expect(saveWorkbook(book, 'xlsb')).rejects.toThrow(/sheet references/);
});

it.each(['Missing!A1', 'SUM(Mar:Jan!A1)', "'[Other.xlsb]Feb'!B3"])(
	'does not invent a local link for %s',
	async (formula) => {
		const book = await loadWorkbook(fixture('linked-formulas'), options);
		putCell(book.sheets[0]!, 1, 0, { formula, value: 0 });
		await expect(saveWorkbook(book, 'xlsb')).rejects.toThrow(/formula/);
	},
);

it('uses original tab positions and bars spans across skipped worksheets', async () => {
	const book = readBook(await mainPart(fixture('linked-formulas')), main, 1000);
	const tabs = new Map([
		[0, 0],
		[1, 1],
		[3, 2],
	]);
	const parts = new Map([
		[0, 'summary'],
		[1, 'jan'],
		[2, 'mar'],
	]);
	const refs = formulaSheetIndexes(book, tabs, parts);
	expect(refs.indexes.has('jan:mar')).toBe(false);
	expect(refs.tabs.get('mar')).toBe(3);
	expect(refs.skipped[1]).not.toBe(refs.skipped[4]);
});
