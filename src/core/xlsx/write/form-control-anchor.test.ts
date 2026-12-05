import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../../xml/index';
import { createEditSession, loadXlsx, saveXlsx, type FormControlObject } from '../index';

// Form controls Excel 16 wrote through COM (`__fixtures__/generate-excel-shapes.ps1`).
const fixture = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-shapes.xlsx')),
	);

const controlNamed = (book: Awaited<ReturnType<typeof loadXlsx>>, name: string) => {
	const index = book.sheets[0]!.drawings.findIndex(
		(d) => d.kind === 'formControl' && d.name === name,
	);
	return { index, control: book.sheets[0]!.drawings[index] as FormControlObject };
};

/** A control's `controlPr/anchor` markers, namespace declarations left out. */
const sheetAnchor = (sheet: string, shapeId: number) =>
	(new RegExp(`<control shapeId="${shapeId}"[\\s\\S]*?</control>`).exec(sheet)?.[0] ?? '')
		.replace(/ xmlns:\w+="[^"]*"/g, '')
		.replace(/^[\s\S]*?<anchor[^>]*>|<\/anchor>[\s\S]*$/g, '');

describe('moving a form control', () => {
	it('writes the new place to the drawing, the sheet control and the VML shape', async () => {
		const book = await loadXlsx(fixture());
		const { index, control } = controlNamed(book, 'Check Box 1');
		const anchor = {
			from: { col: 5, row: 3, colOffset: 9525 * 4, rowOffset: 9525 * 2 },
			to: { col: 7, row: 5, colOffset: 9525 * 10, rowOffset: 9525 * 6 },
		};
		createEditSession(book).setDrawingAnchor(0, index, anchor);
		expect(control.moved).toBe(true);
		const bytes = await saveXlsx(book);
		const zip = await JSZip.loadAsync(bytes);
		const drawing = await zip.file('xl/drawings/drawing1.xml')!.async('string');
		const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
		const vml = await zip.file('xl/drawings/vmlDrawing1.vml')!.async('string');
		// Every part stays well-formed with its namespaces declared.
		expect(() => parseXml(sheet)).not.toThrow();
		expect(() => parseXml(drawing)).not.toThrow();
		const shape = drawing.slice(
			drawing.lastIndexOf('<xdr:from>', drawing.indexOf('"Check Box 1"')),
		);
		expect(shape).toMatch(
			/^<xdr:from><xdr:col>5<\/xdr:col><xdr:colOff>38100<\/xdr:colOff><xdr:row>3<\/xdr:row><xdr:rowOff>19050<\/xdr:rowOff><\/xdr:from><xdr:to><xdr:col>7<\/xdr:col>/,
		);
		expect(sheetAnchor(sheet, 1025)).toBe(
			'<from><xdr:col>5</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>19050</xdr:rowOff></from>' +
				'<to><xdr:col>7</xdr:col><xdr:colOff>95250</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>57150</xdr:rowOff></to>',
		);
		const start = vml.indexOf('_x0000_s1025');
		expect(vml.slice(start, vml.indexOf('</v:shape>', start))).toMatch(
			/<x:Anchor>\s*5, 4, 3, 2, 7, 10, 5, 6<\/x:Anchor>/,
		);
		// The other controls stay where they were.
		const original = await (
			await JSZip.loadAsync(fixture())
		)
			.file('xl/worksheets/sheet1.xml')!
			.async('string');
		expect(sheetAnchor(sheet, 1026)).toBe(sheetAnchor(original, 1026));
		const again = controlNamed(await loadXlsx(bytes), 'Check Box 1').control;
		expect(again.anchor.from).toEqual(anchor.from);
		expect(again.legacyAnchor?.from).toEqual(anchor.from);
		expect(again.controlType).toBe('checkbox');
	});

	it('keeps unmoved controls as read', async () => {
		const zip = await JSZip.loadAsync(await saveXlsx(await loadXlsx(fixture())));
		const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
		const original = await (
			await JSZip.loadAsync(fixture())
		)
			.file('xl/worksheets/sheet1.xml')!
			.async('string');
		for (const id of [1025, 1026, 1027, 1028])
			expect(sheetAnchor(sheet, id)).toBe(sheetAnchor(original, id));
	});
});
