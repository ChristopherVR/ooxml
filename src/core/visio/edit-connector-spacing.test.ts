import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { connectorPolyline } from './edit-connector-follow';
import { topShape } from './edit-connector';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { visioConnectorMovePreviews } from './ui/connector-preview';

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

it('uses both walking ends for a one-run connector, with room on the other side for a third', async () => {
	const pair = await drawing(7, 2);
	const saved = (await editVsdx(pair, [connect('5')])).bytes;
	expect(await route(saved, '3')).toEqual([p(1.5, 2), p(6.5, 2)]);
	expect(await route(saved, '4')).toEqual([p(1.5, 2.25), p(6.5, 2.25)]);
	expect(await route(saved, '5')).toEqual([p(1.5, 1.75), p(6.5, 1.75)]);
	const page = (await parseVsdx(saved)).pages[0]!;
	expect(page.layout?.lineAdjustFrom).toBe(1);
	expect(page.connectors.map((row) => row.toShapeId)).toEqual(['1', '2', '1', '2', '1', '2']);
	const moved = await editVsdx(saved, [{ type: 'move-shape', pageId, shapeId: '2', x: 6, y: 2 }]);
	expect(await route(moved.bytes, '4')).toEqual([p(1.5, 2.25), p(5.5, 2.25)]);
	expect(await route(moved.bytes, '5')).toEqual([p(1.5, 1.75), p(5.5, 1.75)]);
	const previews = visioConnectorMovePreviews(page, new Set(['2']), p(-1, 0));
	for (const preview of previews) {
		const path = await route(moved.bytes, preview.connectorId);
		expect(preview.points).toEqual(path.map(({ x, y }) => p(x, page.height - y)));
	}
	expect(previews).toHaveLength(3);
});

it('spaces the two legs of a shared elbow independently with the page X and Y distances', async () => {
	const saved = await drawing(5, 6);
	expect(await route(saved, '3')).toEqual([p(1.5, 2), p(5, 2), p(5, 5.5)]);
	expect(await route(saved, '4')).toEqual([p(1.5, 2.25), p(5.125, 2.25), p(5.125, 5.5)]);
});

it('respects the page separation policy for parallel vertical routes', async () => {
	for (const policy of [0, 1, 2, 3]) {
		const saved = await drawing(1, 8, policy);
		const x = policy === 1 ? 1.125 : 1;
		expect(await route(saved, '4')).toEqual([p(x, 2.5), p(x, 7.5)]);
	}
	await expect(drawing(1, 8, 4)).rejects.toMatchObject({ code: 'INVALID_EDIT' });
});
