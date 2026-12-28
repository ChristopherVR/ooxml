import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { VisioEdit } from './edit-commands';
import { cell, fixture, row, section, shape } from './test-fixtures';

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

	it('is there for a line that leaves where it begins to its master', async () => {
		const place = [cell('BeginX', 1), cell('BeginY', 2), cell('EndX', 2), cell('EndY', 1)].join('');
		const master = (contents: string) =>
			shape(
				'5',
				cell('PinX', 1.5, 'GUARD((BeginX+EndX)/2)') +
					cell('PinY', 1.5, 'GUARD((BeginY+EndY)/2)') +
					cell('Width', 1, 'GUARD(EndX-BeginX)') +
					cell('Height', -1, 'GUARD(EndY-BeginY)') +
					cell('LocPinX', 0.5, 'GUARD(Width*0.5)') +
					cell('LocPinY', -0.5, 'GUARD(Height*0.5)') +
					cell('Angle', 0, 'GUARD(0DA)') +
					cell('FlipX', 0, 'GUARD(FALSE)') +
					cell('FlipY', 0, 'GUARD(FALSE)') +
					cell('ObjType', 2) +
					contents +
					section(
						'Geometry',
						cell('NoFill', 1) +
							row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
							row(2, 'LineTo', cell('X', 0) + cell('Y', -1)) +
							row(3, 'LineTo', cell('X', 1) + cell('Y', -1)),
					),
				'Type="Shape"',
			);
		let visio = await fresh();
		let { bytes } = await visio.editVsdx(
			await fixture({
				masters: [{ id: '4', shapes: master(place) }],
				pages: [{ id: '0', contents: '<Shapes/>' }],
			}),
			[
				{
					type: 'insert-master-instance',
					pageId: '0',
					shapeId: '1',
					masterId: '4',
					x: 1.5,
					y: 1.5,
				},
			],
		);
		const saved = await (
			await JSZip.loadAsync(bytes)
		)
			.file('visio/pages/page1.xml')!
			.async('string');
		expect(saved).not.toContain('BeginX"');
		vi.resetModules();
		visio = await fresh();
		({ bytes } = await visio.editVsdx(bytes, [
			{ type: 'move-shape', pageId: '0', shapeId: '1', x: 3.5, y: 4 },
		]));
		expect(visio.hasRouting()).toBe(true);
		expect((await visio.parseVsdx(bytes)).pages[0]!.shapes[0]!.transform.slice(4)).toEqual([
			3, 4.5,
		]);
	});
});
