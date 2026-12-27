import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { editVsdx } from '../edit';
import type { VisioEdit } from '../edit-commands';
import type { VisioShape, VisioStyle } from '../model';
import { normalizeVisioPageGeometry } from '../page-scale';
import { parseVsdx } from '../parser';
import { visioDataGraphicEdits, visioRemoveDataGraphicEdits } from './data-graphics';
import { visioFormatPainterEdits, visioFormatPainterSnapshot } from './format-painter';
import { visioFormatTargetShape, visioTextFormattingState } from './formatting';
import { visioOwnPaint } from './own-paint';
import { assertViewableDocument, demoDocument } from './index';
import { visioShapeFormattingState } from './shape-formatting';
import { visioTextDialogValues } from './text-dialog';

/*
 * A drawing Visio 16 saved, with stencil shapes on colored layers (see layer-paint-native.md).
 * Their own fill is green, their line blue and their text #00a0a0.
 */
const source = new Uint8Array(
	readFileSync(new URL('../__fixtures__/layer-paint-native.vsdx', import.meta.url)),
);
const part = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
/** Only these shapes of the drawing, the first of them on the layers `members`. */
const only = async (names: readonly string[], members = '0') => {
	const zip = await JSZip.loadAsync(source);
	const xml = await part(source);
	const kept = names.map((name, index) => {
		const at = xml.lastIndexOf('<Shape ', xml.indexOf(`Name='${name}'`));
		const own = xml.slice(at, xml.indexOf('</Shape>', at) + 8);
		return index ? own : own.replace(/(N='LayerMember' V=')[^']*/, `$1${members}`);
	});
	const start = xml.indexOf('<Shapes>') + 8;
	zip.file(
		'visio/pages/page1.xml',
		`${xml.slice(0, start)}${kept.join('')}</Shapes></PageContents>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
};
/** The value of a cell the shape has itself, or `undefined` where its master gives it. */
const cellOf = async (bytes: Uint8Array, id: string, name: string) => {
	const xml = await part(bytes);
	const at = xml.search(new RegExp(`<Shape ID=['"]${id}['"]`));
	const own = xml.slice(at, xml.indexOf('</Shape>', at));
	return new RegExp(`<Cell N=['"]${name}['"] V=['"]([^'"]*)`).exec(own)?.[1]?.toLowerCase();
};
const open = async (bytes: Uint8Array, name: string) => {
	const document = await parseVsdx(bytes);
	const page = document.pages[0]!;
	return { document, page, shape: page.shapes.find((shape) => shape.name === name)! };
};

it.each([
	['one layer', '0'],
	['two layers of one color', '0;1'],
	['no colored layer', '6'],
])('gives a shape on %s its own fill back after Color by Value', async (_, members) => {
	const name = 'instance on red';
	let bytes = await only([name], members);
	const { page, shape } = await open(bytes, name);
	const target = { pageId: page.id, shapeId: shape.id };
	expect(shape.style.fill).toBe(members === '6' ? '#00ff00' : '#ffffff');
	const run = async (edits: readonly VisioEdit[]) => ({ bytes } = await editVsdx(bytes, edits));
	const data = { label: 'Cost', prompt: '', type: 'string', format: '', value: '5' } as const;
	await run([{ type: 'set-shape-data', ...target, row: 'Cost', data }]);
	await run(
		visioDataGraphicEdits((await open(bytes, name)).page, [shape.id], {
			kind: 'color',
			field: 'Cost',
		}),
	);
	expect(await cellOf(bytes, shape.id, 'FillForegnd')).not.toBe('#00ff00');
	await run(visioRemoveDataGraphicEdits((await open(bytes, name)).page, [shape.id], 'color'));
	expect(await cellOf(bytes, shape.id, 'FillForegnd')).toBe('#00ff00');
	expect(visioOwnPaint((await open(bytes, name)).shape).style.fill).toBe('#00ff00');
});

it('copies the own colors of a shape on a colored layer with Format Painter', async () => {
	const drawing = await only(['instance on red', 'master with a layer']);
	const { document, page, shape } = await open(drawing, 'instance on red');
	const target = page.shapes[1]!;
	const snapshot = visioFormatPainterSnapshot(document, page, shape.id)!;
	const { bytes } = await editVsdx(drawing, visioFormatPainterEdits(page, snapshot, [target.id])!);
	expect(await cellOf(bytes, target.id, 'FillForegnd')).toBe('#00ff00');
	expect(await cellOf(bytes, target.id, 'FillBkgnd')).toBe('#ffff00');
	expect(await cellOf(bytes, target.id, 'LineColor')).toBe('#0000ff');
	expect(await cellOf(bytes, target.id, 'Color')).toBe('#00a0a0');
	// The layer still paints it.
	expect((await open(bytes, target.name)).shape.style).toMatchObject({
		fill: '#ffffff',
		lineColor: '#a000a0',
	});
});

it('reads the formatting of a shape on a colored layer from its own cells', async () => {
	const { page, shape } = await open(await only(['instance on red'], '2'), 'instance on red');
	expect(shape.style).toMatchObject({ fill: '#ffffff', lineColor: '#ff0000', fillOpacity: 0.5 });
	const own = visioFormatTargetShape(page, shape.id)!;
	expect(own.style).toMatchObject({ fill: '#00ff00', lineColor: '#0000ff', fillOpacity: 1 });
	expect(visioShapeFormattingState([own])).toMatchObject({
		fillBackgroundColor: '#ffff00',
		fillTransparency: 0,
		lineTransparency: 0,
	});
	expect(visioTextFormattingState([own]).fontColor).toBe('#00a0a0');
	expect(visioTextDialogValues(own)).toMatchObject({ fontColor: '#00a0a0', fontTransparency: 0 });
	expect(own.text.plainText).toBe(shape.text.plainText);
	expect(own.ownPaint).toBeUndefined();
});

it('reads a text background from the own cells, and no layer from a shape without one', async () => {
	const { page, shape } = await open(source, 'text background 50% on red');
	expect(shape.text).toMatchObject({ backgroundColor: '#ffffff', backgroundOpacity: 1 });
	const plain = page.shapes.find(({ name }) => name === 'text background 50% on ')!;
	const { backgroundColor, backgroundOpacity } = visioOwnPaint(shape).text;
	expect({ backgroundColor, backgroundOpacity }).toEqual({
		backgroundColor: plain.text.backgroundColor,
		backgroundOpacity: 0.5,
	});
	expect(backgroundColor).not.toBe('#ffffff');
	expect(plain.ownPaint).toBeUndefined();
	expect(visioOwnPaint(plain)).toBe(plain);
});

it('scales the own gradient of a shape with its page, once', () => {
	const gradient = () => ({
		type: 'linear' as const,
		start: [0, 0] as const,
		end: [4, 2] as const,
		stops: [
			{ offset: 0, color: '#000000', opacity: 1 },
			{ offset: 1, color: '#ffffff', opacity: 1 },
		],
	});
	const document = structuredClone(demoDocument);
	const [own, shared] = document.pages[0]!.shapes as [VisioShape, VisioShape];
	const paint = (shape: VisioShape, style: VisioStyle) => ({
		style,
		text: { color: '#000000' },
		runs: shape.text.runs.map(() => ({ color: '#000000' })),
	});
	own.ownPaint = paint(own, { ...own.style, fillGradient: gradient() });
	shared.style.fillGradient = gradient();
	shared.ownPaint = paint(shared, { ...shared.style });
	assertViewableDocument(document);
	normalizeVisioPageGeometry([own, shared], 0.5, () => {});
	expect(own.ownPaint.style.fillGradient).toMatchObject({ end: [2, 1] });
	expect(shared.style.fillGradient).toMatchObject({ end: [2, 1] });
});

it('refuses a scene whose own paint does not go with its text', () => {
	const document = structuredClone(demoDocument);
	const shape = document.pages[0]!.shapes[0]!;
	const text = { color: '#000000' };
	const runs = [...shape.text.runs.map(() => text), text];
	for (const wrong of [{}, 5, { style: shape.style, text, runs }]) {
		Object.assign(shape, { ownPaint: wrong });
		expect(() => assertViewableDocument(document)).toThrow('own paint');
	}
});
