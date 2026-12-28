import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { canonicalCellName } from './formula-cell-names';
import { cell, fixture, rectangle, shape } from './test-fixtures';

const f = (name: string, value: string | number, formula: string, unit = '') =>
	`<Cell N="${name}" V="${value}"${unit && ` U="${unit}"`} F="${formula}"/>`;
const section = (name: string, rows: string) => `<Section N="${name}">${rows}</Section>`;
const row = (name: string, cells: string) => `<Row N="${name}">${cells}</Row>`;
const box = `${cell('PinX', 2)}${cell('PinY', 2)}${cell('Width', 1)}${cell('Height', 1)}${f('LocPinX', 0.5, 'Width*0.5')}${f('LocPinY', 0.5, 'Height*0.5')}${rectangle}`;
const source = (extra = '', pageCells = '') =>
	fixture({
		pages: [{ id: '0', pageCells, contents: `<Shapes>${shape('1', box + extra)}</Shapes>` }],
	});
const at = { pageId: '0', shapeId: '1' };
const page = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
const edit = async (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	(await editVsdx(bytes, edits)).bytes;
const resize = (width: number): VisioEdit => ({ type: 'resize-shape', ...at, width, height: 1 });

it.each([
	['User.Cost.Value', 'user.cost'],
	['Prop.Value', 'prop.value'],
	['Controls.X2', 'controls.row_2'],
	['Controls.Row_1.X', 'controls.row_1'],
	['Controls.YDyn1', 'controls.row_1.ydyn'],
	['Controls.Text.Y', 'controls.text.y'],
	['Connections.Row_3.Y', 'connections.y3'],
	['Connections.Top.X', 'connections.top.x'],
	['Width', 'width'],
])('knows %s as %s', (cell, name) => {
	expect(canonicalCellName(cell)).toBe(name);
});

describe('cells that follow other cells of the shape', () => {
	it.each([
		['Scratch.X1', section('Scratch', `<Row IX="0">${f('X', 1, 'Width*1')}</Row>`)],
		['Controls.Row_1', section('Control', row('Row_1', f('X', 1, 'Width*1')))],
		[
			'Controls.Row_1.XDyn',
			section('Control', row('Row_1', cell('X', 0) + f('XDyn', 1, 'Width*1'))),
		],
		['Connections.X1', section('Connection', `<Row IX="0">${f('X', 1, 'Width*1')}</Row>`)],
		['Connections.Top.X', section('Connection', row('Top', f('X', 1, 'Width*1')))],
	])('follows %s, which a resize changes', async (name, rows) => {
		const reader = section('User', row('Twice', f('Value', 2, `${name}*2`, 'IN')));
		const xml = await page(await edit(await source(rows + reader), resize(3)));
		expect(xml).toContain(`<Cell N="Value" V="6" U="IN" F="${name}*2"/>`);
	});
});

it('edits a page with an instance of a master with several named handles', async () => {
	const zip = await JSZip.loadAsync(
		readFileSync(new URL('./__fixtures__/sheet-values-original.vsdx', import.meta.url)),
	);
	const master = 'visio/masters/master1.xml';
	const handle = (name: string) =>
		`<Row N="${name}"><Cell N="X" V="0.5" F="Width*0.5"/><Cell N="Y" V="0"/></Row>`;
	const xml = (await zip.file(master)!.async('string')).replace(
		/(?=<Section N='Geometry')/,
		`<Section N="Control">${handle('One')}${handle('Two')}</Section>`,
	);
	expect(xml).toContain('"Two"');
	zip.file(master, xml);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	// The shape beside it: every edit reads what depends on it in the whole drawing.
	await expect(
		editVsdx(bytes, [{ type: 'move-shape', pageId: '0', shapeId: '2', x: 3, y: 1 }]),
	).resolves.toBeDefined();
});
