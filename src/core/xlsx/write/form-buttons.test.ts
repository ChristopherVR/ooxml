// Controls without a drawing of their own (from a binary file, a copied sheet or another person of
// a shared workbook) in the VML of a sheet, alone and beside the controls of a file.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../../xml/index';
import type { FormControlObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

const drop: FormControlObject = {
	kind: 'formControl',
	controlType: 'dropdown',
	name: 'Pick_one <é>',
	caption: 'Green & blue',
	captionFont: { family: 'Aptos Narrow', sizePt: 11 },
	dropStyle: 'combo',
	linkedCell: '$C$3',
	listRange: '$A$2:$A$4',
	selected: 2,
	shapeId: 0x4000_0001,
	sourceXml: '',
	vmlOnly: true,
	anchor: {
		from: { row: 30, col: 1, rowOffset: 0, colOffset: 0 },
		to: { row: 32, col: 3, rowOffset: 0, colOffset: 0 },
	},
};
const controls = (book: Workbook) =>
	book.sheets[0]!.drawings.filter((d): d is FormControlObject => d.kind === 'formControl');

describe('writing a control in VML alone', () => {
	it('keeps its name, font and style', async () => {
		const book = createWorkbook();
		book.sheets[0]!.drawings.push(structuredClone(drop));
		const [read] = controls(await loadXlsx(await saveXlsx(book)));
		const { shapeId: _id, sourceXml: _xml, ...rest } = drop;
		expect(read).toMatchObject(rest);
	});

	it.each([
		[undefined, false, false],
		['oneCell', false, true],
		['absolute', true, true],
	] as const)('says what one that is %s does not do', async (editAs, move, size) => {
		const book = createWorkbook();
		book.sheets[0]!.drawings.push({ ...structuredClone(drop), ...(editAs && { editAs }) });
		const saved = await saveXlsx(book);
		const zip = await JSZip.loadAsync(saved);
		const name = Object.keys(zip.files).find((part) => part.endsWith('.vml'))!;
		const vml = await zip.file(name)!.async('string');
		// Excel reads them the other way round than their names say.
		expect(vml.includes('<x:MoveWithCells/>')).toBe(move);
		expect(vml.includes('<x:SizeWithCells/>')).toBe(size);
		expect(controls(await loadXlsx(saved))[0]?.editAs).toBe(editAs);
	});

	it('adds it to the drawing of a file and leaves the controls there alone', async () => {
		const bytes = readFileSync(
			path.join(import.meta.dirname, '..', '__fixtures__', 'excel-shapes.xlsx'),
		);
		const book = await loadXlsx(new Uint8Array(bytes));
		const before = controls(book).map((control) => control.name);
		book.sheets[0]!.drawings.push(structuredClone(drop));
		const saved = await saveXlsx(book);
		const again = controls(await loadXlsx(saved));
		expect(again.map((control) => control.name)).toEqual([...before, drop.name]);
		expect(new Set(again.map((control) => control.shapeId)).size).toBe(again.length);
		expect(again.filter((control) => control.vmlOnly)).toHaveLength(1);
		const zip = await JSZip.loadAsync(saved);
		const vml = await zip.file('xl/drawings/vmlDrawing1.vml')!.async('string');
		expect(() => parseXml(vml)).not.toThrow();
	});

	it('writes a whole number for a spinner whose linked cell has a fraction', async () => {
		const bytes = readFileSync(
			path.join(import.meta.dirname, '..', '__fixtures__', 'excel-shapes.xlsx'),
		);
		const book = await loadXlsx(new Uint8Array(bytes));
		const cell = book.sheets[0]!.rows.get(4)?.get(2);
		if (!cell) throw new Error('The spinner has no linked cell');
		cell.value = 3.5;
		const read = controls(await loadXlsx(await saveXlsx(book)));
		expect(read.find((control) => control.name === 'Spinner 7')?.value).toBe(3);
	});
});
