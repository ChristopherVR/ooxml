import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { loadWorkbook, saveWorkbook } from '../load';
import { RT } from './ids';
import { readRecords } from './records';
import { part, record, u32 } from './records-fixtures';
import { CellRecordChanges } from './write-offsets';
import { patchMerges } from './write-merges';

const options = { fileName: 'copy.xlsb' };
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/xlsb/${name}.xlsb`, import.meta.url));

it('adds, replaces and removes merged cells in a native copy', async () => {
	let bytes: Uint8Array = fixture('standard-row-30');
	const save = async (edit: (session: ReturnType<typeof createEditSession>) => void) => {
		const book = await loadWorkbook(bytes, options);
		edit(createEditSession(book));
		bytes = await saveWorkbook(book, 'xlsb');
		return (await loadWorkbook(bytes, options)).sheets[0]!.merges;
	};
	const area = parseRange('D3:E4')!;
	expect(await save((s) => s.merge(0, area, 'merge'))).toEqual([area]);
	const row = parseRange('D8:F8')!;
	expect(await save((s) => s.merge(0, row, 'center'))).toEqual([area, row]);
	expect(await save((s) => s.unmerge(0, area))).toEqual([row]);
	expect(await save((s) => s.unmerge(0, row))).toEqual([]);
	expect(Object.keys((await JSZip.loadAsync(bytes)).files).sort()).toEqual(
		Object.keys((await JSZip.loadAsync(fixture('standard-row-30'))).files).sort(),
	);
});

function patch(...tail: number[][]) {
	const bytes = part(record(RT.beginSheetData), record(RT.endSheetData), ...tail, record(130));
	const input = readRecords(bytes, 'sheet', 100);
	const edits = new CellRecordChanges(bytes, 10_000);
	patchMerges(input, bytes, edits, [parseRange('A1:B1')!], 100);
}

it('refuses a first merge where the position in the sheet is not certain', () => {
	const unknown = record(4000);
	expect(() => patch(record(RT.beginAFilter), unknown, record(RT.endAFilter))).not.toThrow();
	expect(() => patch(unknown)).toThrow('merged cells');
	expect(() => patch(record(177, u32(2)), record(178))).toThrow('merged cells');
});
