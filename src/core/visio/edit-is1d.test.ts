import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx } from './edit';
import { evaluateVisioFormula } from './formula';
import { parseVsdx } from './parser';

const pagePart = 'visio/pages/page1.xml';
const rectangleFormula = 'IF(IS1D(),99,Width/1in)';
const lineFormula = 'IF(IS1D(),(EndX-BeginX)/1in,99)';
const stretch = { type: 'resize-shape', pageId: '0', shapeId: '1', width: 6, height: 4 } as const;
const endpoint = {
	type: 'move-line-endpoint',
	pageId: '0',
	shapeId: '2',
	endpoint: 'end',
	x: 5,
	y: 1,
} as const;
const options = { now: new Date('2000-01-01T12:00:00Z') };

function withMeasure(page: string, id: string, value: number, formula: string) {
	const pattern = new RegExp(`(<Shape\\b(?=[^>]*\\bID="${id}")[^>]*>[\\s\\S]*?)(</Shape>)`);
	expect(page).toMatch(pattern);
	return page.replace(pattern, (_, body: string, end: string) => {
		return (
			body +
			`<Section N="User"><Row N="Measure"><Cell N="Value" V="${value}" F="${formula}"/></Row></Section>` +
			end
		);
	});
}

async function fixture(rectangle = rectangleFormula, line = lineFormula) {
	const created = await editVsdx(
		await createVsdx(),
		[
			{ type: 'create-rectangle', pageId: '0', shapeId: '1', x: 3, y: 4, width: 3, height: 4 },
			{ type: 'create-line', pageId: '0', shapeId: '2', beginX: 0, beginY: 1, endX: 3, endY: 1 },
		],
		options,
	);
	const zip = await JSZip.loadAsync(created.bytes);
	let page = await zip.file(pagePart)!.async('string');
	page = withMeasure(page, '1', 3, rectangle);
	page = withMeasure(page, '2', 3, line);
	zip.file(pagePart, page, { date: options.now });
	zip.file('custom/independent.bin', new Uint8Array([27, 3, 0, 183]), { date: options.now });
	return zip.generateAsync({ type: 'uint8array' });
}

it('requires actual shape context rather than guessing the dimensionality', () => {
	const resolve = () => {
		throw new Error('Presence checks must not evaluate endpoint values.');
	};
	for (const oneDimensional of [false, true])
		expect(
			evaluateVisioFormula('IS1D()', resolve, { oneDimensional: () => oneDimensional }),
		).toEqual({
			value: oneDimensional ? 1 : 0,
			unit: 'scalar',
		});
	expect(() => evaluateVisioFormula('IS1D()', resolve)).toThrow(/local shape context/);
	expect(() => evaluateVisioFormula('IS1D(0)', resolve)).toThrow(/argument count/);
});

it('recalculates 1D and 2D guards against each edited shape and preserves saved formulas', async () => {
	const original = await fixture();
	const baseZip = await JSZip.loadAsync(original);
	const saved = await editVsdx(original, [stretch, endpoint], options);
	expect(saved.changedParts).toEqual([pagePart]);
	expect(saved.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
	const afterZip = await JSZip.loadAsync(saved.bytes, { checkCRC32: true });
	const page = await afterZip.file(pagePart)!.async('string');
	expect(page).toContain(`V="6" F="${rectangleFormula}"`);
	expect(page).toContain(`V="5" F="${lineFormula}"`);
	for (const [name, entry] of Object.entries(baseZip.files))
		if (!entry.dir && name !== pagePart)
			expect(await afterZip.file(name)!.async('uint8array'), name).toEqual(
				await entry.async('uint8array'),
			);
	const reopened = await parseVsdx(saved.bytes);
	expect(reopened.pages[0]!.shapes.map(({ width }) => width)).toEqual([6, 5]);
	const restored = await editVsdx(
		saved.bytes,
		[
			{ ...stretch, width: 3 },
			{ ...endpoint, x: 3 },
		],
		options,
	);
	const xml = await (await JSZip.loadAsync(restored.bytes)).file(pagePart)!.async('string');
	expect(xml).toContain(`V="3" F="${rectangleFormula}"`);
	expect(xml).toContain(`V="3" F="${lineFormula}"`);
});

it('does not edit a malformed partial line as though the shape was a rectangle', async () => {
	const zip = await JSZip.loadAsync(await fixture());
	const page = await zip.file(pagePart)!.async('string');
	const partial = page.replace(/<Cell\b[^>]*\bN="(?:BeginY|EndX|EndY)"[^>]*\/>/g, '');
	expect(partial).not.toBe(page);
	expect(partial).toContain('N="BeginX" V="0"');
	zip.file(pagePart, partial, { date: options.now });
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	const original = bytes.slice();
	await expect(editVsdx(bytes, [endpoint], options)).rejects.toThrow();
	expect(bytes).toEqual(original);
});

it('refreshes TYPE-dependent numeric caches on ordinary local shapes', async () => {
	const rectangle = 'IF(TYPE()=72,Width/1in,999)';
	const line = 'IF(TYPE()=72,(EndX-BeginX)/1in,999)';
	const original = await fixture(rectangle, line);
	const saved = await editVsdx(original, [stretch, endpoint], options);
	expect(saved.changedParts).toEqual([pagePart]);
	expect(saved.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
	const zip = await JSZip.loadAsync(saved.bytes, { checkCRC32: true });
	const xml = await zip.file(pagePart)!.async('string');
	expect(xml).toContain(`V="6" F="${rectangle}"`);
	expect(xml).toContain(`V="5" F="${line}"`);
	const reopened = await parseVsdx(saved.bytes);
	expect(reopened.pages[0]!.shapes.map(({ width }) => width)).toEqual([6, 5]);
});

it('does not guess the object type without proven sheet context', () => {
	const resolve = () => {
		throw new Error('TYPE must not read cell values.');
	};
	expect(() => evaluateVisioFormula('TYPE()', resolve)).toThrow(/local shape context/);
	expect(() => evaluateVisioFormula('TYPE(1)', resolve)).toThrow(/argument count/);
});
