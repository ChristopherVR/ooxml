import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { Editor } from './collab/test-support/live-editor';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';
import { cell, fixture, shape } from './test-fixtures';
import { snapshotEdits } from './ui/edit-commands';

/**
 * `layer-edit-native.vsdx` is drawn by Visio 16, and the JSON next to it holds what it left in the
 * Color and ColorTrans of each layer when both were set
 * (`scripts/office/visio/record-visio-layer-edit.ps1`).
 */
interface Case {
	readonly name: string;
	readonly row: string;
	readonly refused?: boolean;
	readonly saved: Readonly<Record<'Color' | 'ColorTrans', string>>;
}
const url = (name: string) => new URL(`./__fixtures__/${name}`, import.meta.url);
const native = () => new Uint8Array(readFileSync(url('layer-edit-native.vsdx')));
const { cases } = JSON.parse(readFileSync(url('layer-edit-native.json'), 'utf8')) as {
	cases: Case[];
};
const set = (bytes: Uint8Array, layerId: string, change: object) =>
	editVsdx(bytes, [{ type: 'set-layer-properties', pageId: '0', layerId, ...change }]);
async function layerCells(bytes: Uint8Array, row: string) {
	const zip = await JSZip.loadAsync(bytes);
	const root = parseXml(await zip.file('visio/pages/pages.xml')!.async('string')).documentElement;
	const found = Array.from(root.getElementsByTagName('*')).find(
		(node) =>
			node.localName === 'Row' &&
			attribute(node, 'IX') === row &&
			attribute(node.parentNode as Element, 'N') === 'Layer',
	)!;
	return Object.fromEntries(
		children(found, 'Cell').map((node) => [
			attribute(node, 'N')!,
			(attribute(node, 'V') ?? '') + (attribute(node, 'F') ? ` = ${attribute(node, 'F')}` : ''),
		]),
	);
}
const layered = (rows: string, contents = '') =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('LayerMember', '0') + contents)}</Shapes>`,
				pageCells: `<Section N="Layer">${rows}</Section>`,
			},
		],
	});
const row = (extra: string) => `<Row IX="0">${cell('Name', 'Flow')}${extra}</Row>`;

describe('the color of a layer', () => {
	it.each(cases)('leaves what Visio saves over "$name"', async (item) => {
		const change =
			item.name === 'kept' ? { color: null } : { color: '#C00000', colorTransparency: 0.4 };
		if (item.refused) {
			await expect(set(native(), item.row, change)).rejects.toMatchObject({
				code: 'EDIT_PROTECTED_CELL',
			});
			return;
		}
		const saved = await set(native(), item.row, change);
		expect(saved.changedParts).toEqual(['visio/pages/pages.xml']);
		expect(await layerCells(saved.bytes, item.row)).toMatchObject(item.saved);
		const layer = (await parseVsdx(saved.bytes)).pages[0]!.layers![Number(item.row)]!;
		expect(layer.color).toBe(item.name === 'kept' ? undefined : '#c00000');
	});

	it('changes nothing when the layer has that color already', async () => {
		const bytes = await layered(row(cell('Color', '#c00000') + cell('ColorTrans', '0.4')));
		const same = await set(bytes, '0', { color: '#c00000', colorTransparency: 0.4 });
		expect(same.changedParts).toEqual([]);
	});

	it('refuses a color that a formula on the page reads', async () => {
		const bytes = await layered(
			row(cell('Color', '255')),
			`<Cell N="LineColor" V="255" F="ThePage!Layers.Color"/>`,
		);
		await expect(set(bytes, '0', { color: '#c00000' })).rejects.toMatchObject({
			code: 'UNSUPPORTED_LAYER_EDIT',
		});
		expect((await set(bytes, '0', { lock: true })).changedParts).toHaveLength(1);
	});

	it.each([
		{ color: 'red' },
		{ color: '#12345' },
		{ color: 4 },
		{ colorTransparency: 1.5 },
		{ colorTransparency: NaN },
	])('refuses %o', async (change) => {
		const edit = { type: 'set-layer-properties', pageId: '0', layerId: '0', ...change };
		expect(() => snapshotEdits([edit as never])).toThrow(/layer color/);
	});

	it('reaches the others in a shared drawing and is undone alone', async () => {
		const start = await layered(row(cell('Color', '255')), '<Text>Old</Text>');
		const editor = new Editor(start);
		await editor.edit({
			type: 'set-layer-properties',
			pageId: '0',
			layerId: '0',
			color: '#c00000',
			colorTransparency: 0.4,
		});
		const theirs = await editVsdx(start, [
			{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'Theirs' },
		]);
		await editor.receive(theirs.bytes);
		const page = async () => (await parseVsdx(editor.history.current.bytes)).pages[0]!;
		expect((await page()).layers![0]).toMatchObject({ color: '#c00000', colorOpacity: 0.6 });
		expect((await page()).shapes[0]!.text.plainText.trim()).toBe('Theirs');
		await editor.step('undo');
		expect((await page()).layers![0]!.color).toBeUndefined();
		expect((await page()).shapes[0]!.text.plainText.trim()).toBe('Theirs');
		await editor.step('redo');
		expect((await page()).layers![0]!.color).toBe('#c00000');
	});
});
