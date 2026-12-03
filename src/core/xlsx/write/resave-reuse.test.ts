import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { loadXlsx } from '../read/index';
import { createWorkbook, createWorksheet } from '../workbook';
import { saveXlsx } from './index';

const entries = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const out = new Map<string, string>();
	for (const [name, file] of Object.entries(zip.files))
		if (!file.dir) out.set(name, await file.async('string'));
	return out;
};

function workbook(sheets: number) {
	const wb = createWorkbook();
	for (let s = 0; s < sheets; s++) {
		const sheet = s === 0 ? wb.sheets[0]! : createWorksheet(`S${s}`, s + 1);
		if (s) wb.sheets.push(sheet);
		for (let r = 0; r < 300; r++)
			for (let c = 0; c < 8; c++)
				putCell(sheet, r, c, c < 3 ? { value: `text ${(r + c) % 41}` } : { value: r * c + 0.5 });
	}
	return wb;
}

describe('re-saving a workbook where one sheet changed', () => {
	it('keeps the unchanged sheets identical and rewrites the changed one', async () => {
		const wb = workbook(4);
		const first = await entries(await saveXlsx(wb));
		const untouched = await entries(await saveXlsx(wb));
		for (const [name, text] of first) expect(untouched.get(name)).toBe(text);

		putCell(wb.sheets[2]!, 0, 0, { value: 'edited text' });
		putCell(wb.sheets[2]!, 1, 4, { value: 99 });
		const bytes = await saveXlsx(wb);
		const edited = await entries(bytes);
		for (const name of ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml'])
			expect(edited.get(name)).toBe(first.get(name));
		expect(edited.get('xl/worksheets/sheet3.xml')).not.toBe(first.get('xl/worksheets/sheet3.xml'));
		expect(edited.get('xl/sharedStrings.xml')).toContain('edited text');

		const reloaded = await loadXlsx(bytes);
		expect(getCell(reloaded.sheets[2]!, 0, 0)?.value).toBe('edited text');
		expect(getCell(reloaded.sheets[2]!, 1, 4)?.value).toBe(99);
		expect(getCell(reloaded.sheets[1]!, 5, 1)?.value).toBe(getCell(wb.sheets[1]!, 5, 1)?.value);
	});
});
