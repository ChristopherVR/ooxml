import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { readZipParts, SourceIndex } from '../read/package';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';
import { scanRelIds, sourceRelIds } from './source-rel-ids';

/** The ids as found by searching the whole part (what the scan must agree with). */
function wholePart(xml: string) {
	const out: { drawing?: string; legacy?: string } = {};
	const drawing = /<(?:\w+:)?drawing\b[^>]*\br:id="([^"]+)"/.exec(xml)?.[1];
	if (drawing) out.drawing = drawing;
	const legacy = /<(?:\w+:)?legacyDrawing\b[^>]*\br:id="([^"]+)"/.exec(xml)?.[1];
	if (legacy) out.legacy = legacy;
	return out;
}

const ROWS = '<row r="1"><c r="A1" t="str"><f>"sheetData&gt;"</f><v>sheetData&gt;</v></c></row>';
const PARTS = [
	`<worksheet><sheetData>${ROWS}</sheetData><drawing r:id="rId2"/><legacyDrawing r:id="rId3"/></worksheet>`,
	`<x:worksheet><x:sheetData>${ROWS}</x:sheetData><x:drawing r:id="rId7"/></x:worksheet>`,
	'<worksheet><sheetData/><legacyDrawing r:id="rId1"/></worksheet>',
	'<worksheet><drawing r:id="rIdEarly"/><sheetData></sheetData></worksheet>',
	'<worksheet><dimension ref="A1"/><drawing r:id="rId9"/></worksheet>',
	`<worksheet><sheetData>${ROWS}</sheetData></worksheet>`,
	`<worksheet><sheetData>${ROWS}<row r="2"><c r="A2" t="str"><v>a sheetData> b</v></c></row></sheetData><drawing r:id="rId4"/></worksheet>`,
];

describe('sourceRelIds', () => {
	it.each(PARTS)('finds the ids the whole part holds: %s', (xml) => {
		expect(scanRelIds(xml)).toEqual(wholePart(xml));
	});

	it('reads a part once per source and hands out copies', async () => {
		const wb = createWorkbook();
		putCell(wb.sheets[0]!, 0, 0, { value: 1 });
		const source = new SourceIndex(await readZipParts(await saveXlsx(wb)));
		const part = 'xl/worksheets/sheet1.xml';
		let reads = 0;
		const text = source.text.bind(source);
		source.text = (name: string) => {
			if (name === part) reads++;
			return text(name);
		};
		const first = sourceRelIds(source, part);
		expect(first).toEqual(wholePart(text(part) ?? ''));
		first.drawing = 'changed';
		expect(sourceRelIds(source, part)).toEqual(wholePart(text(part) ?? ''));
		expect(reads).toBe(1);
	});
});
