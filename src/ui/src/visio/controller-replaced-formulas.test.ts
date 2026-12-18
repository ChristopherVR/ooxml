import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { editVsdx, parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import { ViewerController } from './controller';

/** Shapes Visio 16 drew with formulas in PinX and Width, and a shape that reads each of them. */
const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/replaced-formulas-native');
const file = (type: string) => readFileSync(`${fixture}.${type}`);
const { cases } = JSON.parse(file('json').toString('utf8')) as {
	cases: { operation: string; name: string; shapeId: string }[];
};
const shapeOf = (operation: string, name: string) =>
	cases.find((item) => item.operation === operation && item.name === name)!.shapeId;
const move = (name: string, x: number): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId: shapeOf('move', name),
	x,
	y: 2,
});
const resize: VisioEdit = {
	type: 'resize-shape',
	pageId: '0',
	shapeId: shapeOf('resize', 'other-sheet'),
	width: 3,
	height: 0.5,
	anchor: { x: 0, y: 0.5 },
};

async function open() {
	const controller = new ViewerController(
		parseVsdx,
		vi.fn(),
		async (source, commands) => {
			const result = await editVsdx(source, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
		async () => 'unused',
	);
	await controller.load(new Uint8Array(file('vsdx')));
	const page = async () =>
		(await JSZip.loadAsync(controller.exportVsdx().bytes))
			.file('visio/pages/page1.xml')!
			.async('string');
	return { controller, page };
}

it('undoes and redoes replaced formulas and recalculated readers as one step', async () => {
	const { controller, page } = await open();
	const before = await page();
	await controller.applyEdits([move('own-cell', 5), move('other-sheet', 6), resize]);
	const after = await page();
	expect(after).not.toBe(before);
	expect(before).toMatch(/F=['"]Width\*2['"]/);
	expect(after).not.toMatch(/F=['"]Width\*2['"]/);
	await controller.undo();
	expect(await page()).toBe(before);
	expect(controller.state.edit.canUndo).toBe(false);
	await controller.redo();
	expect(await page()).toBe(after);
	expect(controller.state.edit.canRedo).toBe(false);
	controller.destroy();
});

it('changes nothing and adds no undo step when one shape of a selection is refused', async () => {
	const { controller, page } = await open();
	const before = await page();
	for (const held of ['guard', 'bound-outside'])
		await expect(
			controller.applyEdits([move('own-cell', 5), move(held, 5), move('other-sheet', 6)]),
		).rejects.toMatchObject({ code: 'EDIT_PROTECTED_CELL' });
	expect(await page()).toBe(before);
	expect(controller.state.edit.canUndo).toBe(false);
	controller.destroy();
});
