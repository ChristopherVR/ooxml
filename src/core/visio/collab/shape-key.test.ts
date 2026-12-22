import { afterEach, expect, it } from 'vitest';
import { createVsdx, editVsdx, type VisioEdit } from '../index';
import { linkedPeers } from './test-support/linked-peers';

let room: Awaited<ReturnType<typeof linkedPeers>> | undefined;
afterEach(() => room?.destroy());
const box = (shapeId: string, x: number): VisioEdit => ({
	pageId: '0',
	type: 'create-rectangle',
	shapeId,
	x,
	y: 2,
	width: 1,
	height: 1,
});

it('tells a shape from a new one that takes its id in one change', async () => {
	const bytes = (await editVsdx(await createVsdx(), [box('1', 2), box('2', 5)])).bytes;
	room = await linkedPeers(2, bytes);
	const [a, b] = room.peers;
	const before = b!.binding.shapeKey('0', '1');
	const other = b!.binding.shapeKey('0', '2');
	expect(before).toBeTruthy();
	expect(b!.binding.shapeKey('0', '99')).toBeUndefined();
	const { editor } = b!.side;
	const adopt = editor.applyRemote.bind(editor);
	const during: (string | undefined)[] = [];
	editor.applyRemote = async (next, change) => {
		await adopt(next, change);
		// The editor renders here, before the binding has finished.
		during.push(b!.binding.shapeKey('0', '1'), b!.binding.shapeKey('0', '2'));
	};
	await room.apart('offline', async () => {
		await room!.edit(a!, [{ pageId: '0', type: 'delete-shape', shapeId: '1' }]);
		await room!.edit(a!, [box('1', 8)]);
	});
	expect(during).toEqual([a!.binding.shapeKey('0', '1'), other]);
	expect(b!.binding.shapeKey('0', '1')).toBe(during[0]);
	expect(during[0]).not.toBe(before);
});
