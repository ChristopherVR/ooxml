import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import type { ViewerState } from './controller';
import { registerViewerControls } from './office-ui';
import { askMasterEdit } from './stencil-master-dialog';
import { selectionColors } from './viewer-color-menus';

/** Stencil shapes on colored layers; their own fill is green, their line blue, their text #00a0a0. */
const drawing = parseVsdx(
	new Uint8Array(
		readFileSync(resolve(process.cwd(), '../core/visio/__fixtures__/layer-paint-native.vsdx')),
	),
);

it('shows the own colors of a shape its layer paints in the ribbon and the Format pane', async () => {
	const model = await drawing;
	const page = model.pages[0]!;
	const shape = page.shapes.find(({ name }) => name === 'instance on red')!;
	expect(shape.style).toMatchObject({ fill: '#ffffff', lineColor: '#ff0000' });
	const state = {
		document: model,
		pageIndex: 0,
		selectedShapes: [{ id: shape.id, pageId: page.id }],
	} as unknown as ViewerState;
	expect(selectionColors(state)).toMatchObject({
		fill: '#00ff00',
		line: '#0000ff',
		font: '#00a0a0',
	});
});

it('edits a master with its own colors, whatever its layer paints', async () => {
	const [shape] = (await drawing).masters!.find(({ name }) => name === 'layered')!.shapes;
	expect(shape!.style.fill).toBe('#ffffff');
	registerViewerControls();
	const pane = document.createElement('div');
	document.body.append(pane);
	const answer = askMasterEdit(pane, shape!, (text) => text);
	await Promise.resolve();
	const colors = [...pane.querySelectorAll<HTMLInputElement>('input[type="color"]')];
	expect(colors.map(({ value }) => value)).toEqual(['#00ff00', '#0000ff', '#00a0a0']);
	pane.querySelector('[label="Cancel"]')!.dispatchEvent(new Event('office-command'));
	expect(await answer).toBeUndefined();
	pane.remove();
});
