import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { VisioEdit } from './edit-commands';

// The routing code is loaded with the first edit that needs it. The other tests of a worker load
// it too, so each case starts from fresh modules.
beforeEach(() => vi.resetModules());
afterEach(() => vi.resetModules());

const fresh = async () => ({
	...(await import('./index')),
	...(await import('./routing-code')),
	...(await import('./ui/templates')),
});
const box = (shapeId: string, x: number): VisioEdit => ({
	type: 'create-rectangle',
	pageId: '0',
	shapeId,
	x,
	y: 4,
	width: 1,
	height: 1,
});
const line = (connect: object): VisioEdit =>
	({
		type: 'create-line',
		pageId: '0',
		shapeId: '3',
		beginX: 2,
		beginY: 4,
		endX: 6,
		endY: 4,
		...connect,
	}) as VisioEdit;

describe('the code that routes connectors', () => {
	it('is not loaded by edits of a page without connectors', async () => {
		const visio = await fresh();
		let bytes = await visio.createTemplateVsdx('blank');
		for (const edits of [
			[box('1', 2), box('2', 6)],
			[{ type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 5 }],
			[{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 2, height: 1 }],
			[{ type: 'delete-shape', pageId: '0', shapeId: '2' }],
		] as VisioEdit[][])
			({ bytes } = await visio.editVsdx(bytes, edits));
		expect(visio.hasRouting()).toBe(false);
		expect(() => visio.routing()).toThrow(/not loaded/);
	});

	it('is there when a connector is drawn, and when a shape it is glued to moves', async () => {
		let visio = await fresh();
		let { bytes } = await visio.editVsdx(await visio.createTemplateVsdx('blank'), [
			box('1', 2),
			box('2', 6),
		]);
		({ bytes } = await visio.editVsdx(bytes, [
			line({ connect: { begin: '1', end: '2', route: 'right-angle' } }),
		]));
		expect(visio.hasRouting()).toBe(true);
		vi.resetModules();
		visio = await fresh();
		expect(visio.hasRouting()).toBe(false);
		({ bytes } = await visio.editVsdx(bytes, [
			{ type: 'move-shape', pageId: '0', shapeId: '2', x: 6, y: 7 },
		]));
		expect(visio.hasRouting()).toBe(true);
		const page = (await visio.parseVsdx(bytes)).pages[0]!;
		expect(page.connectors.map((row) => row.fromCell).sort()).toEqual(['BeginX', 'EndX']);
	});
});
