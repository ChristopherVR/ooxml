import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { VisioShape } from '../model';
import { parseVsdx } from '../parser';
import { childScene } from '../scene-3d';
import { drawSceneMembers, loadVisioSolids, visioSolidBudget } from './solids';

const file = new URL('../__fixtures__/solids-in-groups-native.vsdx', import.meta.url);
const page = (await parseVsdx(new Uint8Array(readFileSync(file)))).pages[0]!;
const group = page.shapes.find((shape) => shape.name === 'angle in angle')!;
const view = childScene(group, group.transform, undefined)!;
const [panel, insert] = group.children as [VisioShape, VisioShape];
const glass = { ...panel, style: { ...panel.style, fillOpacity: 0.5 } };
await loadVisioSolids();

it('clips the insert only after its body has been painted behind the panel', () => {
	const paint = (ready: boolean, hidden?: VisioShape, children = [glass, insert]) => {
		const order: string[] = [];
		const visible = hidden && new WeakMap([[hidden, false]]);
		drawSceneMembers(
			{ ...group, children },
			view,
			visible,
			(shape, scene) => {
				if (shape !== hidden)
					order.push(scene?.floor === undefined ? shape.id : `front of ${shape.id}`);
			},
			(shape) => {
				if (ready) order.push(`body of ${shape.id}`);
				return ready;
			},
		);
		return order;
	};
	expect(paint(true)).toEqual([`body of ${insert.id}`, panel.id, `front of ${insert.id}`]);
	expect(paint(false)).toEqual([panel.id, insert.id]);
	expect(paint(true, glass)).toEqual([insert.id]);
	expect(paint(true, insert)).toEqual([panel.id]);
	const clear = { ...panel, style: { ...panel.style, fillOpacity: 0 } };
	expect(paint(true, undefined, [clear, insert])).toEqual([panel.id, insert.id]);
	const other = { ...insert, id: 'other', style: { ...insert.style, fillOpacity: 0.5 } };
	expect(paint(true, undefined, [glass, other])).toEqual([panel.id, other.id]);
	expect(paint(true, other, [glass, other, insert])).toEqual(paint(true));
});

it('splits only the insert’s share of the page budget between its two passes', () => {
	const budget = (outer: VisioShape) =>
		visioSolidBudget([
			{
				...page,
				shapes: Array.from({ length: 12 }, () => ({ ...group, children: [outer, insert] })),
			},
		]);
	const opaque = budget(panel);
	const through = budget(glass);
	expect(through.places).toBe(opaque.places);
	expect(through.each).toBe(opaque.each);
	const passes: string[] = [];
	drawSceneMembers(
		{ ...group, children: [glass, insert] },
		view,
		undefined,
		(shape, scene) => {
			if (scene?.split) passes.push(shape.id);
		},
		(shape, scene) => {
			if (scene.split) passes.push(shape.id);
			return true;
		},
	);
	expect(passes).toEqual([insert.id, insert.id]);
});
