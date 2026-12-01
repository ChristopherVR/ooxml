import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, shape, rectangle, section } from './test-fixtures';

// Visio 16 keeps small caps in `Char.Style` bit 8; `Char.Case` has no small-caps value (a 3 is
// drawn as plain text by TEXTWIDTH and every export, and a Case under Style 8 changes nothing):
// `scripts/office/visio/record-visio-small-caps.ps1`.
const command = { type: 'format-text' as const, pageId: '0', shapeId: '1' };
const source = (cells: string) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('PinX', 3) + cell('PinY', 3) + cell('Width', 4) + cell('Height', 2) + rectangle + section('Character', `<Row IX="0">${cells}</Row>`) + '<Text>Ab cd</Text>')}</Shapes>`,
			},
		],
	});
const run = async (bytes: Uint8Array) =>
	(await parseVsdx(bytes)).pages[0]!.shapes[0]!.text.runs[0]!;
const xml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');

describe('Visio small caps', () => {
	it('reads Style bit 8 as small caps, whatever the Case, and Case 3 as plain text', async () => {
		expect((await run(await source(cell('Style', 8)))).textCase).toBe('small-caps');
		expect((await run(await source(cell('Style', 9) + cell('Case', 1)))).textCase).toBe(
			'small-caps',
		);
		expect(await run(await source(cell('Case', 3)))).not.toHaveProperty('textCase');
		expect((await run(await source(cell('Case', 1)))).textCase).toBe('all-caps');
		expect((await run(await source(cell('Case', 2)))).textCase).toBe('initial-caps');
	});

	it('writes small caps as the Style bit, with the other bits and a Normal Case', async () => {
		const saved = await editVsdx(await source(cell('Style', 1) + cell('Case', 1)), [
			{ ...command, textCase: 'small-caps' },
		]);
		const out = await xml(saved.bytes);
		expect(out).toContain('N="Style" V="9"');
		expect(out).toContain('N="Case" V="0"');
		expect(await run(saved.bytes)).toMatchObject({ bold: true, textCase: 'small-caps' });
		expect(
			(await editVsdx(saved.bytes, [{ ...command, textCase: 'small-caps' }])).changedParts,
		).toEqual([]);
	});

	it('clears the Style bit when the case changes, and keeps bold', async () => {
		const small = await editVsdx(await source(cell('Style', 9)), [
			{ ...command, textCase: 'all-caps' },
		]);
		expect(await xml(small.bytes)).toContain('N="Style" V="1"');
		expect(await run(small.bytes)).toMatchObject({ bold: true, textCase: 'all-caps' });
		const normal = await editVsdx(await source(cell('Style', 8)), [
			{ ...command, textCase: 'normal' },
		]);
		expect(await run(normal.bytes)).not.toHaveProperty('textCase');
	});
});
