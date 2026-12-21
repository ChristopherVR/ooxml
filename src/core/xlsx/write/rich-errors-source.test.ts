// `#SPILL!` and `#CALC!` have no cell-XML form: Excel stores them as `#VALUE!` with a `vm` index
// into the value metadata, which names an `_error` rich value ([MS-XLSX] 2.3.6.1.3). A workbook
// from Excel keeps its own `vm` indices through a save, so they are written back only while they
// still name that rich error, and nothing is appended to rich-data parts the save cannot read or
// whose indices a new value would collide with.
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/index';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

const NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';

const at = (wb: Workbook, r: number, c: number) => getCell(wb.sheets[0]!, r, c)?.value ?? null;

const parts = (bytes: Uint8Array) => {
	const files = unzipSync(bytes);
	return (name: string) => (files[name] ? strFromU8(files[name]!) : undefined);
};

// Excel's own structures carry a subType, and a spill's offsets, in its own key order.
const STRUCTURES = `<rvStructures xmlns="${NS}" count="3"><s t="_error"><k n="colOffset" t="i"/><k n="errorType" t="i"/><k n="rwOffset" t="i"/><k n="subType" t="i"/></s><s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s><s t="_error"><k n="errorType" t="i"/></s></rvStructures>`;
const VALUES = `<rvData xmlns="${NS}" count="3"><rv s="0"><v>0</v><v>8</v><v>2</v><v>1</v></rv><rv s="1"><v>13</v><v>2</v></rv><rv s="2"><v>10</v></rv></rvData>`;

describe('rich error values in a file Excel wrote', () => {
	/** A package as Excel writes it, with the rich-data parts given. */
	async function excelFile(rich: {
		values?: string;
		structures?: string;
		metadata?: string;
	}): Promise<Uint8Array> {
		const wb = createWorkbook({ sheets: ['S'] });
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 0, '=1/0');
		const files = unzipSync(await saveXlsx(wb));
		const sheet = strFromU8(files['xl/worksheets/sheet1.xml']!);
		files['xl/worksheets/sheet1.xml'] = strToU8(
			sheet.replace(
				/<sheetData>.*<\/sheetData>/,
				'<sheetData><row r="1"><c r="A1" t="e" vm="1"><v>#VALUE!</v></c><c r="B1" t="e" vm="2"><v>#VALUE!</v></c><c r="C1" t="e" vm="3"><v>#VALUE!</v></c></row></sheetData>',
			),
		);
		const bk = (i: number) =>
			`<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`;
		files['xl/metadata.xml'] = strToU8(
			rich.metadata ??
				`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="${NS}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="3">${bk(0)}${bk(1)}${bk(2)}</futureMetadata><valueMetadata count="3"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk><bk><rc t="1" v="2"/></bk></valueMetadata></metadata>`,
		);
		if (rich.values !== undefined) files['xl/richData/rdrichvalue.xml'] = strToU8(rich.values);
		if (rich.structures !== undefined)
			files['xl/richData/rdrichvaluestructure.xml'] = strToU8(rich.structures);
		const rels = strFromU8(files['xl/_rels/workbook.xml.rels']!).replace(
			'</Relationships>',
			'<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>' +
				(rich.values === undefined
					? ''
					: '<Relationship Id="rId91" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue" Target="richData/rdrichvalue.xml"/>') +
				(rich.structures === undefined
					? ''
					: '<Relationship Id="rId92" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure" Target="richData/rdrichvaluestructure.xml"/>') +
				'</Relationships>',
		);
		files['xl/_rels/workbook.xml.rels'] = strToU8(rels);
		files['[Content_Types].xml'] = strToU8(
			strFromU8(files['[Content_Types].xml']!).replace(
				'</Types>',
				'<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/><Override PartName="/xl/richData/rdrichvalue.xml" ContentType="application/vnd.ms-excel.rdrichvalue+xml"/><Override PartName="/xl/richData/rdrichvaluestructure.xml" ContentType="application/vnd.ms-excel.rdrichvaluestructure+xml"/></Types>',
			),
		);
		return zipSync(files);
	}
	it('reads #SPILL! and #CALC! beside another rich error (#BLOCKED!)', async () => {
		const wb = await loadXlsx(await excelFile({ values: VALUES, structures: STRUCTURES }));
		expect([0, 1, 2].map((c) => at(wb, 0, c))).toEqual([
			{ error: '#SPILL!' },
			{ error: '#CALC!' },
			{ error: '#BLOCKED!' },
		]);
		// Every cell keeps the vm the file gave it.
		expect([0, 1, 2].map((c) => getCell(wb.sheets[0]!, 0, c)?.valueMetadata)).toEqual([1, 2, 3]);
		// Saved again, the source's own rich values are reused.
		const resaved = await saveXlsx(wb);
		const part = parts(resaved);
		expect(part('xl/richData/rdrichvalue.xml')).toBe(VALUES);
		expect(part('xl/worksheets/sheet1.xml')).toMatch(
			/<c r="A1" t="e" vm="1">.*<c r="B1" t="e" vm="2">.*<c r="C1" t="e" vm="3">/,
		);
		const again = await loadXlsx(resaved);
		expect([0, 1, 2].map((c) => at(again, 0, c))).toEqual([
			{ error: '#SPILL!' },
			{ error: '#CALC!' },
			{ error: '#BLOCKED!' },
		]);
	});

	it('a cell whose error changed is not written with the vm of the error it had', async () => {
		const wb = await loadXlsx(await excelFile({ values: VALUES, structures: STRUCTURES }));
		expect(at(wb, 0, 0)).toEqual({ error: '#SPILL!' });
		// A recalculation changes the result; the cell still carries the vm of its old rich value.
		getCell(wb.sheets[0]!, 0, 0)!.value = { error: '#CALC!' };
		const back = await loadXlsx(await saveXlsx(wb));
		expect([0, 1, 2].map((c) => at(back, 0, c))).toEqual([
			{ error: '#CALC!' },
			{ error: '#CALC!' },
			{ error: '#BLOCKED!' },
		]);
	});

	it('a source structure part that cannot be read does not fail the save, and gets nothing appended', async () => {
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		files['xl/richData/rdrichvaluestructure.xml'] = strToU8('<rvStructures');
		const wb = await loadXlsx(zipSync(files));
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const part = parts(await saveXlsx(wb));
		expect(part('xl/richData/rdrichvalue.xml')).toBe(VALUES);
		expect(part('xl/richData/rdrichvaluestructure.xml')).toBe('<rvStructures');
		expect(part('xl/worksheets/sheet1.xml')).not.toMatch(/<c r="E1"[^>]* vm=/);
	});

	it('a vm index beyond 2^32 or not a number is read as no rich value and written as it was', async () => {
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		files['xl/metadata.xml'] = strToU8(
			strFromU8(files['xl/metadata.xml']!).replace(
				/<rc t="1" v="2"\/>/,
				'<rc t="1" v="99999999999"/>',
			),
		);
		const wb = await loadXlsx(zipSync(files));
		expect([0, 1, 2].map((c) => at(wb, 0, c))).toEqual([
			{ error: '#SPILL!' },
			{ error: '#CALC!' },
			{ error: '#VALUE!' },
		]);
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const back = await loadXlsx(await saveXlsx(wb));
		expect([0, 1, 4].map((c) => at(back, 0, c))).toEqual([
			{ error: '#SPILL!' },
			{ error: '#CALC!' },
			{ error: '#CALC!' },
		]);
	});

	it('a dangling vm on another error is dropped: it cannot come to name a rich error this save appends', async () => {
		// Two value-metadata blocks, and a #DIV/0! cell whose vm 3 names none of them.
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		const sheet = strFromU8(files['xl/worksheets/sheet1.xml']!);
		files['xl/worksheets/sheet1.xml'] = strToU8(
			sheet.replace(
				'<c r="C1" t="e" vm="3"><v>#VALUE!</v></c>',
				'<c r="C1" t="e" vm="3"><v>#DIV/0!</v></c>',
			),
		);
		files['xl/metadata.xml'] = strToU8(
			strFromU8(files['xl/metadata.xml']!).replace(
				/<valueMetadata count="3">(.*)<bk><rc t="1" v="2"\/><\/bk><\/valueMetadata>/,
				'<valueMetadata count="2">$1</valueMetadata>',
			),
		);
		files['xl/richData/rdrichvalue.xml'] = strToU8(
			`<rvData xmlns="${NS}" count="2"><rv s="2"><v>10</v></rv><rv s="2"><v>10</v></rv></rvData>`,
		);
		const wb = await loadXlsx(zipSync(files));
		expect(at(wb, 0, 2)).toEqual({ error: '#DIV/0!' });
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const resaved = await saveXlsx(wb);
		expect(parts(resaved)('xl/worksheets/sheet1.xml')).toMatch(
			/<c r="C1" t="e"><v>#DIV\/0!<\/v><\/c>/,
		);
		const back = await loadXlsx(resaved);
		expect([at(back, 0, 2), at(back, 0, 4)]).toEqual([{ error: '#DIV/0!' }, { error: '#CALC!' }]);
	});

	it('stores a recalculated rich error when the old vm names a different kind of value', async () => {
		const structures = STRUCTURES.replace('<s t="_error">', '<s t="_other">');
		const wb = await loadXlsx(await excelFile({ values: VALUES, structures }));
		expect(at(wb, 0, 0)).toEqual({ error: '#VALUE!' });
		getCell(wb.sheets[0]!, 0, 0)!.value = { error: '#CALC!' };
		const back = await loadXlsx(await saveXlsx(wb));
		expect(at(back, 0, 0)).toEqual({ error: '#CALC!' });
		expect(at(back, 0, 2)).toEqual({ error: '#BLOCKED!' });
	});

	it('ignores a vendor block when assigning the next rich error index', async () => {
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		files['xl/metadata.xml'] = strToU8(
			strFromU8(files['xl/metadata.xml']!).replace(
				'</futureMetadata>',
				'<vendor:bk xmlns:vendor="urn:vendor"/></futureMetadata>',
			),
		);
		const wb = await loadXlsx(zipSync(files));
		getCell(wb.sheets[0]!, 0, 0)!.value = { error: '#CALC!' };
		const saved = await saveXlsx(wb);
		const back = await loadXlsx(saved);
		expect(at(back, 0, 0)).toEqual({ error: '#CALC!' });
		expect(parts(saved)('xl/metadata.xml')).toContain('vendor:bk');
	});

	it('does not fill a missing future block that another cell already references', async () => {
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		files['xl/metadata.xml'] = strToU8(
			strFromU8(files['xl/metadata.xml']!).replace('<rc t="1" v="2"/>', '<rc t="1" v="3"/>'),
		);
		const wb = await loadXlsx(zipSync(files));
		expect(at(wb, 0, 2)).toEqual({ error: '#VALUE!' });
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const saved = await saveXlsx(wb);
		const back = await loadXlsx(saved);
		expect(at(back, 0, 2)).toEqual({ error: '#VALUE!' });
		expect(parts(saved)('xl/richData/rdrichvalue.xml')).toBe(VALUES);
	});

	it('does not turn an old record into an error by filling its missing structure', async () => {
		const structures = STRUCTURES.replace('<s t="_error"><k n="errorType" t="i"/></s>', '').replace(
			'count="3"',
			'count="2"',
		);
		const wb = await loadXlsx(await excelFile({ values: VALUES, structures }));
		expect(at(wb, 0, 2)).toEqual({ error: '#VALUE!' });
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const saved = await saveXlsx(wb);
		const back = await loadXlsx(saved);
		expect(at(back, 0, 2)).toEqual({ error: '#VALUE!' });
		expect(parts(saved)('xl/richData/rdrichvaluestructure.xml')).toBe(structures);
	});

	it('a rich-data part over the element limit is neither decoded nor appended to (it is carried as it was)', async () => {
		// The reader parses at most 250,000 elements of a rich-data part.
		const filler = '<rv s="2"><v>10</v></rv>'.repeat(125_001);
		const big = `<rvData xmlns="${NS}" count="0"><rv s="0"><v>0</v><v>8</v><v>2</v><v>1</v></rv><rv s="1"><v>13</v><v>2</v></rv><rv s="2"><v>10</v></rv>${filler}</rvData>`;
		const wb = await loadXlsx(await excelFile({ values: big, structures: STRUCTURES }));
		expect([0, 1].map((c) => at(wb, 0, c))).toEqual([{ error: '#VALUE!' }, { error: '#VALUE!' }]);
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const part = parts(await saveXlsx(wb));
		expect(part('xl/richData/rdrichvalue.xml')).toBe(big);
		expect(part('xl/worksheets/sheet1.xml')).toMatch(
			/<c r="A1" t="e" vm="1">.*<c r="E1" t="e"[^>]*><f/,
		);
		expect(part('xl/worksheets/sheet1.xml')).not.toMatch(/<c r="E1"[^>]* vm=/);
	});

	it('a rich-value part without its structure part gets no appended values', async () => {
		const wb = await loadXlsx(await excelFile({ values: VALUES }));
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const part = parts(await saveXlsx(wb));
		expect(part('xl/richData/rdrichvalue.xml')).toBe(VALUES);
		expect(part('xl/richData/rdrichvaluestructure.xml')).toBeUndefined();
	});

	it('kept value metadata that points past the rich values blocks appending (a new value would land there)', async () => {
		// XLRICHVALUE blocks for rich values 0..2, but no rich-data parts at all.
		const wb = await loadXlsx(await excelFile({}));
		expect(at(wb, 0, 0)).toEqual({ error: '#VALUE!' });
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const resaved = await saveXlsx(wb);
		expect(parts(resaved)('xl/richData/rdrichvalue.xml')).toBeUndefined();
		const back = await loadXlsx(resaved);
		expect([at(back, 0, 0), at(back, 0, 4)]).toEqual([{ error: '#VALUE!' }, { error: '#VALUE!' }]);
	});

	it('metadata over the element limit gets nothing appended (the reader would not read it back)', async () => {
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		const padding = '<pad/>'.repeat(250_001);
		files['xl/metadata.xml'] = strToU8(
			strFromU8(files['xl/metadata.xml']!).replace('<metadataTypes', `${padding}<metadataTypes`),
		);
		const wb = await loadXlsx(zipSync(files));
		expect([0, 1, 2].map((c) => getCell(wb.sheets[0]!, 0, c)?.valueMetadata)).toEqual([1, 2, 3]);
		createEditSession(wb, { historyLimit: 0 }).setCellInput(0, 0, 4, '=FILTER(D1:D2,D1:D2>1)');
		const part = parts(await saveXlsx(wb));
		expect(part('xl/richData/rdrichvalue.xml')).toBe(VALUES);
		expect(part('xl/worksheets/sheet1.xml')).toMatch(
			/<c r="A1" t="e" vm="1">.*<c r="B1" t="e" vm="2">.*<c r="C1" t="e" vm="3">/,
		);
		expect(part('xl/worksheets/sheet1.xml')).not.toMatch(/<c r="E1"[^>]* vm=/);
	});

	it('metadata over the element limit is not read for its blocks: every vm is written as it was, one past its blocks too', async () => {
		const files = unzipSync(await excelFile({ values: VALUES, structures: STRUCTURES }));
		const padding = '<pad/>'.repeat(250_001);
		files['xl/metadata.xml'] = strToU8(
			strFromU8(files['xl/metadata.xml']!).replace('<metadataTypes', `${padding}<metadataTypes`),
		);
		// The part holds 3 value-metadata blocks; vm 9 names none of them.
		const sheet = strFromU8(files['xl/worksheets/sheet1.xml']!);
		files['xl/worksheets/sheet1.xml'] = strToU8(
			sheet.replace('</row>', '<c r="D1" t="e" vm="9"><v>#N/A</v></c></row>'),
		);
		const wb = await loadXlsx(zipSync(files));
		expect(getCell(wb.sheets[0]!, 0, 3)?.valueMetadata).toBe(9);
		const part = parts(await saveXlsx(wb));
		expect(part('xl/worksheets/sheet1.xml')).toMatch(
			/<c r="A1" t="e" vm="1">.*<c r="D1" t="e" vm="9"><v>#N\/A<\/v><\/c>/,
		);
	});
});
