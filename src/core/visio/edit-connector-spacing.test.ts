import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { connectorPolyline } from './edit-connector-follow';
import { topShape } from './edit-connector';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { loadConnectorPreviews, visioConnectorMovePreviews } from './ui/connector-preview';

const pageId = '0';
const p = (x: number, y: number) => ({ x, y });
const box = (shapeId: string, x: number, y: number): VisioEdit => ({
	type: 'create-rectangle',
	shapeId,
	pageId,
	x,
	y,
	width: 1,
	height: 1,
});
const connect = (shapeId: string, begin = '1', end = '2'): VisioEdit => ({
	type: 'create-line',
	shapeId,
	pageId,
	route: 'right-angle',
	beginX: 0,
	beginY: 0,
	endX: 1,
	endY: 1,
	connect: { begin, end },
});
async function drawing(x: number, y: number, lineAdjustFrom = 1) {
	const setup = await editVsdx(await createVsdx(), [
		{ type: 'set-page-layout', pageId, lineAdjustFrom, lineToLineX: 0.125, lineToLineY: 0.25 },
	]);
	const drawn = await editVsdx(setup.bytes, [
		box('1', 1, 2),
		box('2', x, y),
		connect('3'),
		connect('4'),
	]);
	return drawn.bytes;
}
async function route(bytes: Uint8Array, id: string) {
	const root = await (await VisioPackage.open(bytes)).readXml('visio/pages/page1.xml');
	return connectorPolyline(topShape(root, id)!)!;
}

it('spreads straight connectors over sides without connection points, as Visio does', async () => {
	await loadConnectorPreviews();
	const pair = await drawing(7, 2);
	const saved = (await editVsdx(pair, [connect('5')])).bytes;
	// "side of 1 in, lines 0.25 in apart" in connector-lanes-native.json.
	expect(await route(saved, '3')).toEqual([p(1.5, 2), p(6.5, 2)]);
	expect(await route(saved, '4')).toEqual([p(1.5, 1.6875), p(6.5, 1.6875)]);
	expect(await route(saved, '5')).toEqual([p(1.5, 2.3125), p(6.5, 2.3125)]);
	const page = (await parseVsdx(saved)).pages[0]!;
	expect(page.layout?.lineAdjustFrom).toBe(1);
	expect(page.connectors.map((row) => row.toShapeId)).toEqual(['1', '2', '1', '2', '1', '2']);
	const moved = await editVsdx(saved, [{ type: 'move-shape', pageId, shapeId: '2', x: 6, y: 2 }]);
	expect(await route(moved.bytes, '4')).toEqual([p(1.5, 1.6875), p(5.5, 1.6875)]);
	expect(await route(moved.bytes, '5')).toEqual([p(1.5, 2.3125), p(5.5, 2.3125)]);
	const previews = visioConnectorMovePreviews(page, new Set(['2']), p(-1, 0));
	for (const preview of previews) {
		const path = await route(moved.bytes, preview.connectorId);
		expect(preview.points).toEqual(path.map(({ x, y }) => p(x, page.height - y)));
	}
	expect(previews).toHaveLength(3);
});

it('gives the connectors of a moved shape their places in order', async () => {
	// The three lines lie 0.3125 in apart. The move puts the middle of the shared side where the
	// second line still is, which must not push the first one aside.
	const saved = (await editVsdx(await drawing(7, 2), [connect('5')])).bytes;
	const moved = await editVsdx(saved, [
		{ type: 'move-shape', pageId, shapeId: '1', x: 1, y: 1.6875 },
		{ type: 'move-shape', pageId, shapeId: '2', x: 7, y: 1.6875 },
	]);
	const levels = await Promise.all(['3', '4', '5'].map((id) => route(moved.bytes, id)));
	expect(levels.map((points) => points[0]!.y)).toEqual([1.6875, 1.375, 2]);
});

it('moves the two ends of a shared elbow by halves of their sides', async () => {
	const saved = await drawing(5, 6);
	expect(await route(saved, '3')).toEqual([p(1.5, 2), p(5, 2), p(5, 5.5)]);
	expect(await route(saved, '4')).toEqual([p(1.5, 2.25), p(4.75, 2.25), p(4.75, 5.5)]);
});

it('spreads lines over a side whatever the page separates', async () => {
	for (const policy of [0, 1, 2, 3])
		expect(await route(await drawing(1, 8, policy), '4')).toEqual([
			p(1.28125, 2.5),
			p(1.28125, 7.5),
		]);
	await expect(drawing(1, 8, 4)).rejects.toMatchObject({ code: 'INVALID_EDIT' });
});

it('ends a line beside the middle of a side on what the shape draws', async () => {
	const oval = (shapeId: string, x: number, y: number): VisioEdit => ({
		type: 'create-ellipse',
		shapeId,
		pageId,
		x,
		y,
		width: 2,
		height: 2,
	});
	const saved = await editVsdx(await createVsdx(), [
		oval('1', 3, 5),
		oval('2', 9, 5),
		connect('3'),
		connect('4'),
	]);
	// Visio 16: y 4.46875, on the circles and not on their boxes.
	const [begin, end] = await route(saved.bytes, '4');
	const reach = Math.sqrt(1 - 0.53125 ** 2);
	expect(begin!.y).toBeCloseTo(4.46875, 6);
	expect(begin!.x).toBeCloseTo(3 + reach, 3);
	expect(end!.x).toBeCloseTo(9 - reach, 3);
});
