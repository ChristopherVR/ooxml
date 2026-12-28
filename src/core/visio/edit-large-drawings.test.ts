/** Edits of drawings that use most of the memory or the work one edit may take. */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, section, shape, straightLine } from './test-fixtures';

const PAGE = 'visio/pages/page1.xml';
const box = (x: number, y: number, width = 0.2, height = 0.2) =>
	cell('PinX', x) +
	cell('PinY', y) +
	cell('Width', width) +
	cell('Height', height) +
	cell('LocPinX', width / 2, 'Width*0.5') +
	cell('LocPinY', height / 2, 'Height*0.5');
/** 400 shapes: the XML of the page takes about 11.5 MiB, so an edit of it is offered from 17.3. */
const filler = Array.from({ length: 400 }, (_, at) =>
	shape(String(10_000 + at), box((at % 90) / 10, 9) + rectangle, 'Type="Shape"'),
).join('');
/** Too little for two copies of the page (23 MiB). */
const limits = { maxXmlHeapBytes: 18 * 1024 * 1024, maxRuntimeMs: 30_000 };
const page = (contents: string, pageCells = '') =>
	fixture({ pages: [{ id: '0', pageCells, contents: `<Shapes>${contents}${filler}</Shapes>` }] });
const codes = ({ diagnostics }: { diagnostics: readonly { code: string }[] }) =>
	diagnostics.map(({ code }) => code);

async function edited(bytes: Uint8Array, command: VisioEdit) {
	expect(codes(await parseVsdx(bytes, { limits }))).not.toContain('edit-size-limit');
	const result = await editVsdx(bytes, [command], { limits });
	const zip = await JSZip.loadAsync(result.bytes);
	return { result, xml: await zip.file(PAGE)!.async('string') };
}

describe('an edit of a drawing that leaves no memory for a second copy of its page', () => {
	it('saves the line jumps the edit changes', async () => {
		const line = (id: string, vertical: boolean) => {
			const [x, y] = vertical ? [0, 1] : [1, 0];
			const ends =
				cell('BeginX', 3 - x) + cell('BeginY', 3 - y) + cell('EndX', 3 + x) + cell('EndY', 3 + y);
			const pose =
				box(3, 3, 2, 0).replace(/ F="[^"]*"/g, '') + cell('Angle', vertical ? Math.PI / 2 : 0);
			const route = cell('OneD', 1) + cell('ShapeRouteStyle', 16) + cell('ConLineRouteExt', 1);
			return shape(id, route + ends + pose + straightLine(2), 'Type="Shape"');
		};
		const bytes = await page(line('1', false) + line('2', true));
		const { xml } = await edited(bytes, {
			type: 'format-shape',
			pageId: '0',
			shapeId: '2',
			lineJumpCode: 2,
			lineJumpStyle: 1,
		});
		expect(xml).toContain('T="ArcTo"');
	});

	it('resizes a shape to its text', async () => {
		const sized =
			box(3, 3, 1, 0.3).replace(
				cell('Height', 0.3),
				cell('Height', 0.3, 'TEXTHEIGHT(TheText,Width)'),
			) +
			section('Character', `<Row IX="0">${cell('Font', 'Arial')}${cell('Size', 1 / 6)}</Row>`) +
			'<Text>a</Text>';
		const { result } = await edited(await page(shape('1', sized, 'Type="Shape"')), {
			type: 'replace-plain-text',
			pageId: '0',
			shapeId: '1',
			text: 'many words that take several lines of the box',
		});
		expect(codes(result)).toContain('edit-text-size');
		expect((await parseVsdx(result.bytes)).pages[0]!.shapes[0]!.height).toBeGreaterThan(0.5);
	});

	it('grows a page with Auto Size', async () => {
		const settings =
			['PageScale', 'DrawingScale', 'DrawingResizeType'].map((name) => cell(name, 1)).join('') +
			cell('DrawingSizeType', 3);
		const bytes = await page(shape('1', box(2, 2) + rectangle, 'Type="Shape"'), settings);
		const move = { type: 'move-shape', pageId: '0', shapeId: '1', x: 12, y: 2 } as const;
		const { result } = await edited(bytes, move);
		expect(codes(result)).toContain('edit-page-auto-size');
		expect((await parseVsdx(result.bytes)).pages[0]!.width).toBe(17);
	});
});

it('changes the size of a page of thousands of glued connectors in time', async () => {
	// Each formula of a connector looked through every connection of the page.
	const count = 5_000;
	const follows = ['FlipX', 'FlipY', 'ResizeMode', 'HideText', 'NoShow', 'Angle', 'LocPinY', 'PinY']
		.map((name) => cell(name, 0, 'Width*0'))
		.join('');
	const connectors = Array.from({ length: count }, (_, at) =>
		shape(
			String(at + 2),
			['BeginX', 'BeginY', 'EndX', 'EndY'].map((name) => cell(name, 1)).join('') + follows,
			'Type="Shape"',
		),
	).join('');
	const connects = Array.from(
		{ length: count },
		(_, at) => `<Connect FromSheet="${at + 2}" FromCell="BeginX" ToSheet="1" ToCell="PinX"/>`,
	).join('');
	const bytes = await fixture({
		pages: [
			{
				id: '0',
				pageCells: cell('PageScale', 1) + cell('DrawingScale', 1) + cell('DrawingSizeType', 3),
				contents: `<Shapes>${shape('1', box(2, 2))}${connectors}</Shapes><Connects>${connects}</Connects>`,
			},
		],
	});
	const size = { type: 'set-page-size', pageId: '0', width: 20, height: 20 } as const;
	const result = await editVsdx(bytes, [size], {
		limits: { maxXmlHeapBytes: 480 * 1024 * 1024, maxRuntimeMs: 6_000 },
	});
	expect(result.changedParts).toEqual(['visio/pages/pages.xml']);
}, 30_000);

it('moves a shape on a page of many instances of a large master', async () => {
	const rows = Array.from(
		{ length: 118 },
		(_, at) => `<Row N="r${at}">${cell('Value', 1, 'Width*0+1')}</Row>`,
	).join('');
	// Reading another shape is what makes each instance one to look through.
	const instance = box(2, 2) + cell('Angle', 0, 'Sheet.1!Angle*0');
	const instances = Array.from({ length: 1_500 }, (_, at) =>
		shape(String(100 + at), instance, 'Type="Shape" Master="2"'),
	).join('');
	const bytes = await fixture({
		masters: [
			{
				id: '2',
				attributes: 'Name="Big" NameU="Big"',
				shapes: shape('5', box(2, 2) + rectangle + section('User', rows), 'Type="Shape"'),
			},
		],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', box(1, 1) + cell('Angle', 0) + rectangle, 'Type="Shape"')}${instances}</Shapes>`,
			},
		],
	});
	const move = { type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 2 } as const;
	const result = await editVsdx(bytes, [move], { limits: { maxRuntimeMs: 30_000 } });
	expect(result.changedParts).toEqual([PAGE]);
}, 60_000);

it('says in plain words that an edit took too long', async () => {
	const bytes = await page(shape('1', box(2, 2) + rectangle, 'Type="Shape"'));
	const move = { type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 2 } as const;
	await expect(editVsdx(bytes, [move], { limits: { maxRuntimeMs: 1 } })).rejects.toMatchObject({
		code: 'LIMIT_RUNTIME',
		message: 'This change took too long and was stopped. The drawing is unchanged.',
	});
});

it('saves a part it changes in place as it saved the copy of one', async () => {
	// Visio ends the XML declaration with CRLF, which a copied part loses and a parsed one keeps.
	const declared = '<?xml version="1.0" encoding="utf-8" ?>\r\n';
	const parts = [PAGE, 'visio/pages/pages.xml'];
	const zip = await JSZip.loadAsync(
		await fixture({
			pages: [
				{
					id: '0',
					pageCells:
						['PageScale', 'DrawingScale'].map((name) => cell(name, 1)).join('') +
						cell('DrawingSizeType', 3),
					contents: `<Shapes>${shape('1', box(2, 2).replace(cell('PinX', 2), cell('PinX', 4.25, 'ThePage!PageWidth*0.5')))}</Shapes>`,
				},
			],
		}),
	);
	for (const part of parts) zip.file(part, declared + (await zip.file(part)!.async('string')));
	const size = { type: 'set-page-size', pageId: '0', width: 20, height: 20 } as const;
	const result = await editVsdx(await zip.generateAsync({ type: 'uint8array' }), [size]);
	expect([...result.changedParts].sort()).toEqual(parts);
	const saved = await JSZip.loadAsync(result.bytes);
	for (const part of parts)
		expect(await saved.file(part)!.async('string')).toMatch(/^<\?xml[^>]*\?>\n</);
});
