import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../../xml/index';
import { createEditSession, loadXlsx, saveXlsx, type FormControlObject } from '../index';
import { movedControlsFragments } from './form-control-anchor';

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

describe('movedControlsFragments', () => {
	const anchor = {
		from: { col: 1, row: 2, colOffset: 0, rowOffset: 0 },
		to: { col: 3, row: 4, colOffset: 0, rowOffset: 0 },
	};
	const moved = { shapeId: 7, moved: true, anchor } as unknown as FormControlObject;

	it('rewrites the markers of the moved control only, keeping their prefix', () => {
		const marker = (tag: string) =>
			`<xdr:${tag}><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
		const control = (id: number) =>
			`<control shapeId="${id}" r:id="rId${id}"><controlPr><anchor>${marker('from')}${marker('to')}</anchor></controlPr></control>`;
		const [out] = movedControlsFragments([control(6) + control(7)], [moved]);
		expect(out!.startsWith(control(6))).toBe(true);
		const rewritten = out!.slice(control(6).length);
		expect(rewritten).toContain('<xdr:from xmlns:xdr=');
		expect(rewritten).toContain(
			'<xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>',
		);
		expect(rewritten).toContain(
			'<xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row>',
		);
		expect(rewritten.endsWith('</controlPr></control>')).toBe(true);
	});

	it('leaves empty and unclosed elements as they are, in linear time', () => {
		const fragment = `<control shapeId="7"/><control shapeId="7"><to>${'<to>a'.repeat(50_000)}</control><control shapeId="7">`;
		const started = performance.now();
		expect(movedControlsFragments([fragment], [moved])).toEqual([fragment]);
		expect(performance.now() - started).toBeLessThan(1000);
	});
});
