import { expect, it } from 'vitest';
import { editVsdx, parseVsdx } from 'ooxml-core/visio';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';
import { ViewerController } from './controller';
import type { CancellableEditor } from './worker-editor';

const edit: CancellableEditor = async (bytes, commands) => {
	const result = await editVsdx(bytes, commands);
	return { ...result, document: await parseVsdx(result.bytes) };
};
const rectangle = (shapeId: string) => ({
	type: 'create-rectangle' as const,
	pageId: '1',
	shapeId,
	x: 2,
	y: 2,
	width: 1,
	height: 1,
});

it('emits dirty-change and mode-change on transitions only', async () => {
	const controller = new ViewerController(
		parseVsdx,
		() => {},
		edit,
		async () => 'unused',
	);
	const seen: Array<[string, unknown]> = [];
	controller.onEvent((name, detail) => {
		if (name === 'dirty-change' || name === 'mode-change') seen.push([name, detail]);
	});
	await controller.load(await createVsdxFixture('Dirty'));
	// A source-backed drawing with permission becomes editable once.
	expect(seen).toEqual([['mode-change', 'edit']]);
	seen.length = 0;
	await controller.applyEdits([rectangle('20')]);
	await controller.applyEdits([rectangle('21')]);
	// Two edits, one transition.
	expect(seen).toEqual([['dirty-change', true]]);
	seen.length = 0;
	controller.markClean();
	expect(seen).toEqual([['dirty-change', false]]);
	seen.length = 0;
	controller.readOnly = true;
	controller.canEdit = false;
	expect(seen).toEqual([['mode-change', 'view']]);
	seen.length = 0;
	controller.readOnly = false;
	expect(seen).toEqual([]);
	controller.canEdit = true;
	expect(seen).toEqual([['mode-change', 'edit']]);
	controller.destroy();
});
