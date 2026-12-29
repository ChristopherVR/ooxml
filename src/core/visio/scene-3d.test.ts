import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { shapeBevel, shapeRotation3d, visioRotation3dMatrix } from './bevel-3d';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { childScene, placedProjection } from './scene-3d';
import { sceneCentre } from './scene-centre';
import { sceneMembers, sceneOrder } from './scene-order';
import { createProjection, extrudePaths } from './solid-3d';

const cells = (values: Record<string, string>) =>
	new Map(Object.entries(values).map(([name, value]) => [name, { name, value }]));
const turn = { x: 0, y: 0, z: 0, perspective: 0, keepTextFlat: false };
const degrees = (value: number) => (value * Math.PI) / 180;
const member = (id: string, x: number, style: object, children: VisioShape[] = []): VisioShape =>
	({
		id,
		width: 1,
		height: 1,
		transform: [1, 0, 0, 1, x, 0],
		children,
		geometry: [{ path: 'M 0 0 L 1 0 L 1 1 L 0 1 Z', fill: true, stroke: true }],
		style: { bevel: { type: 5, width: 0, height: 0 }, ...style },
	}) as unknown as VisioShape;
const lifted = (distance: number) => ({ rotation3d: { ...turn, distance } });

describe('3-D cells', () => {
	it('wraps turns past 180 degrees on each axis without wrapping the field of view', () => {
		const rotation = shapeRotation3d(
			cells({
				RotationXAngle: String(degrees(305)),
				RotationYAngle: String(degrees(-305)),
				RotationZAngle: String(degrees(415)),
				Perspective: String(degrees(415)),
			}),
		)!;
		expect(rotation.x).toBeCloseTo(degrees(305));
		expect(rotation.y).toBeCloseTo(degrees(-305));
		expect(rotation.z).toBeCloseTo(degrees(55));
		expect(rotation.perspective).toBe(Math.PI);
		expect(shapeRotation3d(cells({ RotationYAngle: String(2 * Math.PI) }))).toBeUndefined();
	});

	it('turns the light only when a lighting type is chosen', () => {
		const bevel = (lighting: string) =>
			shapeBevel(
				cells({
					BevelTopType: '5',
					BevelTopWidth: '0.1',
					BevelTopHeight: '0.1',
					BevelLightingType: lighting,
					BevelLightingAngle: '1.5',
				}),
			);
		expect(bevel('1')?.lightingAngle).toBe(1.5);
		expect(bevel('0')?.lightingAngle).toBeUndefined();
		expect(bevel('16')?.lightingAngle).toBeUndefined();
	});
	it('keeps a perspective or a distance that comes without a turn', () => {
		expect(shapeRotation3d(cells({ Perspective: '1' }))).toEqual({ ...turn, perspective: 1 });
		expect(shapeRotation3d(cells({ DistanceFromGround: '2' }))).toEqual({ ...turn, distance: 2 });
		expect(shapeRotation3d(cells({ DistanceFromGround: '1e9' }))?.distance).toBe(100);
		expect(shapeRotation3d(cells({ Perspective: '0' }))).toBeUndefined();
	});
	it('goes on around the circle past half a turn', () => {
		const angle = (value: number) => shapeRotation3d(cells({ RotationXAngle: String(value) }))?.x;
		// Keep the saved angle in the model and compare the resulting projections.
		const matrix = (radians: number) =>
			visioRotation3dMatrix({ x: angle(radians) ?? 0, y: 0, z: 0 });
		const close = (radians: number, digits = 12) =>
			matrix(radians).map((value) => expect.closeTo(value, digits));
		expect(matrix(degrees(200))).toEqual(close(degrees(-160)));
		expect(matrix(degrees(-200))).toEqual(close(degrees(160)));
		expect(angle(degrees(400))).toBeCloseTo(degrees(40), 12);
		expect(angle(degrees(180))).toBe(Math.PI);
		expect(angle(degrees(-180))).toBe(-Math.PI);
		expect(angle(degrees(360))).toBeUndefined();
		// A file holds this for a shape that was turned all the way around.
		expect(matrix(6.283182689185708)).toEqual(close(0, 5));
	});
});

describe('turned groups', () => {
	const scene = createProjection({ ...turn, x: degrees(50) }, { x: 1, y: 1 }, 1);

	it('uses the group box only when there is nothing to measure', async () => {
		const file = new URL('./__fixtures__/scene-centre-native.vsdx', import.meta.url);
		const { pages } = await parseVsdx(new Uint8Array(readFileSync(file)));
		const group = pages[0]!.shapes.find((s) => s.nameU === 'Group label')!;
		group.groupDisplayMode = 0;
		// The label belongs to the group. Its two painted members cover only 1.9 of the 3.4 in.
		const centre = () => sceneCentre(group, group.transform);
		expect(centre()?.x).toBeCloseTo(0.95);
		for (const panel of group.children) panel.geometry = [];
		expect(centre()).toBeUndefined();
		const { projection } = childScene(group, group.transform, undefined, centre())!;
		const middle = [group.width / 2, group.height / 2] as const;
		expect(projection.point(...middle)).toEqual({ x: middle[0], y: middle[1] });
	});

	it('keeps the text box when a tab, break or unmeasured space ends a label', async () => {
		const file = new URL('./__fixtures__/scene-label-centre-native.vsdx', import.meta.url);
		const { pages } = await parseVsdx(new Uint8Array(readFileSync(file)));
		const group = pages[0]!.shapes.find((s) => s.nameU === 'RTL trailing')!;
		const { text } = group.children[2]!;
		const centre = () => sceneCentre(group, group.transform)!.x;
		expect(centre()).toBeLessThan(group.width / 2);
		for (const ending of ['\t', '\n', '\u2028', '\u00a0']) {
			text.plainText = text.runs[0]!.text = 'ONE  ' + ending;
			expect.soft(centre(), 'Character ' + ending.charCodeAt(0)).toBeCloseTo(group.width / 2);
		}
	});

	it('sees a member through the camera of its group, lifted by its distance', () => {
		const placed = placedProjection(scene, [1, 0, 0, 1, 2, 0]);
		const direct = scene.point(2.5, 0.5);
		expect(placed.point(0.5, 0.5).x + 2).toBeCloseTo(direct.x);
		expect(placed.point(0.5, 0.5).y).toBeCloseTo(direct.y);
		// Visio moves a shape lifted half an inch by 0.38 in when it is turned 50 degrees.
		const raised = placedProjection(scene, [1, 0, 0, 1, 2, 0], 0.5);
		expect(Math.abs(raised.point(0.5, 0.5).x - placed.point(0.5, 0.5).x)).toBeCloseTo(0.383, 3);
	});
	it('draws solids from far to near and leaves flat members in their order', () => {
		const [near, far] = [member('near', 0, lifted(0.5)), member('far', 0, lifted(0))];
		expect(sceneOrder([near, far], scene, 1).map((s) => s.id)).toEqual(['far', 'near']);
		expect(sceneOrder([far, near], scene, 1).map((s) => s.id)).toEqual(['far', 'near']);
		const flat = [near, far].map((s) => ({ ...s, style: { ...s.style, bevel: undefined } }));
		expect(sceneOrder(flat as unknown as VisioShape[], scene, 1).map((s) => s.id)).toEqual([
			'near',
			'far',
		]);
		// Seen from behind, the lifted one is the farther one.
		const behind = createProjection({ ...turn, x: degrees(150) }, { x: 1, y: 1 }, 1);
		expect(sceneOrder([far, near], behind, 1).map((s) => s.id)).toEqual(['near', 'far']);
	});
	it('keeps a solid that stands on a flat card in the drawing order', () => {
		const card = member('card', 0, { bevel: undefined });
		const box = member('box', 0, { extrusion: { depth: 0.5, color: '#808080' } });
		const both = [card, box];
		for (const x of [50, -45]) {
			const view = createProjection({ ...turn, x: degrees(x) }, { x: 1, y: 1 }, 1);
			expect(sceneOrder(both, view, 1).map((s) => s.id)).toEqual(['card', 'box']);
		}
		const above = createProjection({ ...turn, y: degrees(50) }, { x: 1, y: 1 }, 1);
		expect(sceneOrder(both, above, 1).map((s) => s.id)).toEqual(['card', 'box']);
	});
	it('orders a blue picture and an orange panel as Visio does with and without a frame', async () => {
		const file = (extension: string) =>
			new Uint8Array(
				readFileSync(new URL('./__fixtures__/scene-order-native.' + extension, import.meta.url)),
			);
		const { pages } = await parseVsdx(file('vsdx'));
		const { width, height, rgb } = decodePng(file('png'))!;
		const groups = pages[0]!.shapes.filter((shape) => shape.kind === 'group');
		expect(groups).toHaveLength(12);
		for (const [index, group] of groups.entries()) {
			const { projection, unit } = childScene(group, group.transform, undefined)!;
			const order = sceneOrder(group.children, projection, unit);
			// Both cover the middle of the tile. Blue there means the picture is on top.
			const x = (((index % 6) + 0.5) * width) / 6;
			const y = (index < 6 ? 0.25 : 0.75) * height;
			const at = (y * width + x) * 3;
			const blue = rgb[at + 2]! - rgb[at]!;
			expect(Math.abs(blue)).toBeGreaterThan(100);
			expect.soft(!!order.at(-1)!.image, group.nameU).toBe(blue > 0);
		}
	});
	it('leaves flat members in their order beside a solid', () => {
		const flat = (id: string, distance: number) =>
			member(id, 0, { bevel: undefined, ...lifted(distance) });
		const aside = member('aside', 5, {});
		const order = [flat('raised', 0.6), flat('later', 0), aside];
		expect(sceneOrder(order, scene, 1).map((s) => s.id)).toEqual(['raised', 'later', 'aside']);
		// A solid that shows nothing does not count as one.
		const unseen = { ...member('unseen', 0, {}), geometry: [] };
		const plain = [flat('raised', 0.6), flat('later', 0), unseen];
		expect(sceneOrder(plain, scene, 1)).toBe(plain);
	});
	it('keeps all five bars over each board as in the Visio 16 export', async () => {
		const file = new URL('./__fixtures__/scene-rotation-native.vsdx', import.meta.url);
		const { pages } = await parseVsdx(new Uint8Array(readFileSync(file)));
		const groups = pages[1]!.shapes.filter((shape) => shape.kind === 'group');
		expect(groups).toHaveLength(3);
		for (const group of groups) {
			const { projection, unit } = childScene(group, group.transform, undefined)!;
			const order = sceneOrder(group.children, projection, unit);
			const board = order.find((shape) => shape.style.extrusion)!;
			expect(board).toBeDefined();
			const bars = order.filter((shape) => shape.style.fill === '#ffffff');
			expect(bars).toHaveLength(5);
			for (const bar of bars) expect(order.indexOf(bar)).toBeGreaterThan(order.indexOf(board));
		}
	});
	it('puts the nearer block in front when a third shape ties with both fronts', () => {
		const view = createProjection({ ...turn, x: degrees(45) }, { x: 1, y: 1 }, 1);
		const style = { extrusion: { depth: 1, color: '#808080' } };
		const left = member('left', 0, style);
		const right = member('right', 1.1, style);
		const bridge = { ...member('bridge', 0.9, { bevel: undefined }), width: 0.3 };
		for (const hidden of [false, true]) {
			const order = sceneOrder([right, { ...bridge, hidden }, left], view, 1);
			expect(order.indexOf(left)).toBeLessThan(order.indexOf(right));
		}
	});
	it('counts the distance and depth of nested groups and bounds the work', () => {
		const inner = member('inner', 0, lifted(1));
		const group = member('group', 0, { bevel: undefined }, [inner]);
		const far = member('far', 0, lifted(0.5));
		expect(sceneOrder([group, far], scene, 1).map((s) => s.id)).toEqual(['far', 'group']);
		const many = Array.from({ length: 401 }, (_, i) => member(String(i), 0, lifted(401 - i)));
		expect(sceneOrder(many, scene, 1)).toBe(many);
	});
	it('hides what of a solid is lower than the face of another one around it', () => {
		const bevel = (type: number) => ({ type, width: 0.2, height: 0.1 });
		const outer = (style: object) => ({
			...member('outer', 0, { fill: '#808080', fillOpacity: 1, bevel: bevel(5), ...style }),
			width: 2,
			height: 2,
			geometry: [{ path: 'M 0 0 L 2 0 L 2 2 L 0 2 Z', fill: true, stroke: true }],
		});
		const inner = (x: number, y: number, distance = 0) =>
			({
				...member('inner', x, { bevel: bevel(1), ...lifted(distance) }),
				transform: [1, 0, 0, 1, x, y],
			}) as unknown as VisioShape;
		const drawn = (...members: object[]) => {
			const { order, floors } = sceneMembers(members as VisioShape[], scene, 1);
			return order.map((shape) => [shape.id, floors.get(shape)]);
		};
		expect(drawn(outer({}), inner(0.5, 0.5))).toEqual([
			['outer', undefined],
			['inner', 0],
		]);
		// The face of a relaxed inset lies lower than its rim, so the inner one shows whatever comes first.
		const relaxed = drawn(inner(0.5, 0.5), outer({ bevel: bevel(2) }));
		expect(relaxed.map(([id]) => id)).toEqual(['outer', 'inner']);
		expect(relaxed[1]![1]).toBeCloseTo(-0.0365, 5);
		// One below that face is not seen at all.
		expect(drawn(outer({}), inner(0.5, 0.5, -0.2)).map(([id]) => id)).toEqual(['inner', 'outer']);
		// On the bevel, beside the solid, and in one that can be seen through nothing is hidden.
		for (const [around, member] of [
			[outer({}), inner(0.9, 0.5)],
			[outer({}), inner(3, 0.5)],
			[outer({ fillOpacity: 0.5 }), inner(0.5, 0.5)],
			[outer({ fill: 'none' }), inner(0.5, 0.5)],
		] as const)
			expect(drawn(around, member).map(([, floor]) => floor)).toEqual([undefined, undefined]);
		// Outlines of very many points are not compared.
		const round = Array.from({ length: 40_000 }, (_, i) => {
			const turn = (i / 40_000) * 2 * Math.PI;
			return `${i ? 'L' : 'M'} ${1 + Math.cos(turn)} ${1 + Math.sin(turn)}`;
		});
		const costly = outer({}) as unknown as VisioShape;
		costly.geometry = [{ path: `${round.join(' ')} Z`, fill: true, stroke: true }];
		const crowd = Array.from({ length: 300 }, () => inner(0.6, 0.5));
		expect(sceneMembers([costly, crowd[0]!], scene, 1).floors.size).toBe(1);
		expect(sceneMembers([costly, ...crowd], scene, 1).floors.size).toBe(0);
		// Seen from the right, its side shows past the right edge of a card.
		const card = outer({ bevel: undefined });
		expect([0.05, 0.5, 0.95].map((x) => drawn(card, inner(x, 0.5))[1]![1])).toEqual([
			0,
			0,
			undefined,
		]);
	});
	it('shows the inner sides of a solid only when asked', () => {
		const square = ['M 0 0 L 2 0 L 2 2 L 0 2 Z'];
		expect(extrudePaths(square, scene, 1)!.sides).toHaveLength(1);
		expect(extrudePaths(square, scene, 1, -1)!.sides.length).toBeGreaterThan(1);
	});
});
