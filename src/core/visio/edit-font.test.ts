import { describe, expect, it } from 'vitest';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, shape, rectangle } from './test-fixtures';

const fontFixture = (formula: string) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape(
					'1',
					cell('Width', 4) +
						cell('Height', 2) +
						rectangle +
						`<Section N="Character"><Row IX="0">${cell('Font', 0, formula.replaceAll('"', '&quot;'))}</Row></Section>`,
				)}</Shapes>`,
			},
		],
	});
const resize = { type: 'resize-shape' as const, pageId: '0', shapeId: '1', width: 8, height: 4 };

it('preserves independent native font lookup formulas during geometry editing', async () => {
	const saved = await editVsdx(await fontFixture('FONT("Arial")'), [resize]);
	const zip = await JSZip.loadAsync(saved.bytes);
	expect(await zip.file('visio/pages/page1.xml')!.async('string')).toContain(
		'FONT(&quot;Arial&quot;)',
	);
	expect((await parseVsdx(saved.bytes)).pages[0]!.shapes[0]!.width).toBe(8);
});
it('keeps the cache of an affected font lookup and reports it as possibly stale', async () => {
	const saved = await editVsdx(await fontFixture('FONT(IF(Width&gt;1,"Arial","Calibri"))'), [
		resize,
	]);
	expect(saved.diagnostics?.map((d) => d.code)).toContain('FORMULA_STALE');
});

const olderFontDrawing = (formula: string) =>
	fixture({
		document: '<FaceNames><FaceName ID="7" Name="Arial" NameU="Arial"/></FaceNames>',
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('Width', 4) + cell('Height', 2) + rectangle)}${shape(
					'2',
					cell('Width', 4) +
						cell('Height', 2) +
						rectangle +
						`<Section N="Character"><Row IX="0">${cell('Font', 7, formula)}</Row></Section><Text><cp IX="0"/>Legacy label</Text>`,
				)}</Shapes>`,
			},
		],
	});
const removeNeighbor = { type: 'delete-shape' as const, pageId: '0', shapeId: '1' };

it('preserves a legacy FONTTOID formula and its numeric cache when deleting an unrelated shape', async () => {
	const original = await olderFontDrawing('FONTTOID(&quot;Arial&quot;)');
	const edited = await editVsdx(original, [removeNeighbor]);
	expect(edited.changedParts).toEqual(['visio/pages/page1.xml']);
	const before = await JSZip.loadAsync(original);
	const after = await JSZip.loadAsync(edited.bytes);
	for (const part of ['visio/document.xml', 'visio/pages/pages.xml'] as const)
		expect(await after.file(part)!.async('uint8array')).toEqual(
			await before.file(part)!.async('uint8array'),
		);
	expect(await after.file('visio/pages/page1.xml')!.async('string')).toContain(
		'N="Font" V="7" F="FONTTOID(&quot;Arial&quot;)"',
	);
	const reopened = (await parseVsdx(edited.bytes)).pages[0]!;
	expect(reopened.shapes.map((item) => item.id)).toEqual(['2']);
	expect(reopened.shapes[0]!.text.fontFamily).toBe('Arial');
});

it('still refuses deletion for a dependent guarded font lookup and a computed font-name address', async () => {
	for (const formula of [
		'GUARD(FONTTOID(IF(Sheet.1!Width&gt;1,&quot;Arial&quot;,&quot;Calibri&quot;)))',
		'FONTTOID(INDIRECT(&quot;Sheet.&quot;&amp;1&amp;&quot;!User.Face&quot;))',
	]) {
		const original = await olderFontDrawing(formula);
		const before = original.slice();
		await expect(editVsdx(original, [removeNeighbor])).rejects.toMatchObject({
			code: 'EDIT_REFERENCED_DELETE',
		});
		expect(original).toEqual(before);
	}
});

const native = process.env.VISIO_NATIVE_PAGE_SCALES_DIR;
describe.skipIf(!native)('native font lookup geometry edits', () => {
	it('edits a native scaled page without dropping its font formula', async () => {
		const source = await readFile(resolve(native!, 'page-scales.vsdx'));
		const saved = await editVsdx(source, [
			{ ...resize, pageId: '6', shapeId: '2' },
			{ type: 'move-shape', pageId: '6', shapeId: '2', x: 6, y: 4 },
		]);
		const model = await parseVsdx(saved.bytes);
		const page = model.pages.find((p) => p.id === '6')!;
		const rectangle = page.shapes.find((s) => s.id === '2')!;
		expect([rectangle.width, rectangle.height]).toEqual([4, 2]);
		expect(rectangle.transform.slice(4)).toEqual([1, 1]);
		expect(page.drawingToPageScale).toBe(0.5);
		const zip = await JSZip.loadAsync(saved.bytes);
		expect(await zip.file(saved.changedParts[0]!)!.async('string')).toContain(
			'FONT(&quot;Arial&quot;)',
		);
	});
});
