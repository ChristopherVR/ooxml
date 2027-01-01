import { expect } from 'vitest';
import { createVsdx, editVsdx, type VisioEdit } from '../../index';
import { joinFrom } from './doc-peers';
import type { linkedPeers } from './linked-peers';

export const pageId = '0';
export const columns = ['Key', 'Label'].map((name) => ({
	name,
	label: name,
	type: 'string' as const,
}));
export const table = (name: string, rows: string[][], fileName?: string): VisioEdit => ({
	type: 'import-data-recordset',
	pageId,
	name,
	primaryKey: 'Key',
	columns,
	rows,
	...(fileName && { source: { kind: 'workbook' as const, fileName, sheet: 'Sheet1' } }),
});
export const refresh = (recordsetId: string, rows: string[][]): VisioEdit => ({
	type: 'refresh-data-recordset',
	pageId,
	recordsetId,
	columns,
	rows,
});
export const link = (shapeId: string, recordsetId = '1', rowId = '1'): VisioEdit => ({
	type: 'link-data-rows',
	pageId,
	recordsetId,
	links: [{ shapeId, rowId }],
});
export async function seed(...edits: VisioEdit[]) {
	const boxes = (
		await editVsdx(
			await createVsdx(),
			['1', '2'].map((shapeId) => ({
				type: 'create-rectangle' as const,
				pageId,
				shapeId,
				x: Number(shapeId) * 2,
				y: 2,
				width: 1,
				height: 1,
			})),
		)
	).bytes;
	return edits.length ? (await editVsdx(boxes, edits)).bytes : boxes;
}
type Room = Awaited<ReturnType<typeof linkedPeers>>;
export async function shared(room: Room) {
	const a = room.peers[0]!;
	await room.settle();
	const peer = await joinFrom(a.session, 'fresh');
	const read = async (side: Pick<typeof a.side, 'model'>) => {
		const model = await side.model();
		return {
			sets: model.dataRecordsets
				?.map(({ id, name, rows, links, connection }) => ({
					id,
					name,
					rows: rows.map((r) => r.values),
					links,
					connection,
				}))
				.sort((x, y) => x.name.localeCompare(y.name)),
			shapes: model.pages[0]!.shapes.map((s) => s.shapeData?.map((p) => [p.value, !!p.dataLinked])),
		};
	};
	const actual = await read(peer);
	for (const peer of room.peers) {
		expect(peer.errors).toEqual([]);
		expect(await read(peer.side)).toEqual(actual);
	}
	return actual;
}
export const initial = table('db', [
	['A', 'old'],
	['B', 'other'],
]);
export const moved = [
	['B', 'new b'],
	['A', 'new a'],
];
export const target = (shapeId: string, rowId: string) => [{ shapeId, rowId, pageId }];
