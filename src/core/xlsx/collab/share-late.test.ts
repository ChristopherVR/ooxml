// Drawings whose code loads with the first of them.
import { beforeEach, expect, it, vi } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { engineState } from '../engine-registry';
import { pictureAnchorAt } from '../layout/anchors';
import { loadSharedDrawings } from '../share/late';
import { createWorkbook } from '../workbook';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

/** As on a page that has met none of these drawings. */
const unload = () => {
	const state = engineState<unknown>('xlsx.lateShare.v1');
	state.kit = undefined;
	state.loading = undefined;
};
beforeEach(unload);

function glb(): Uint8Array {
	const json = new TextEncoder().encode('{"asset":{"version":"2.0"}} ');
	const data = new Uint8Array(20 + json.length);
	const view = new DataView(data.buffer);
	[0x46546c67, 2, data.length, json.length, 0x4e4f534a].forEach((word, n) =>
		view.setUint32(n * 4, word, true),
	);
	data.set(json, 20);
	return data;
}
const insert = (p: Peer, name: string) =>
	p.edit.insertLocalObject(0, {
		kind: 'model3d',
		name,
		bytes: glb(),
		preview: encodePng(1, 1, Uint8Array.of(1, 2, 3)),
		anchor: pictureAnchorAt({ row: 2, col: 3 }, 180, 120),
	});
const names = (p: Peer) =>
	p.edit.workbook.sheets[0]!.drawings.map((d) => (d.kind === 'model3d' ? d.name : d.kind));
const value = (p: Peer, row: number) => p.edit.workbook.sheets[0]!.rows.get(row)?.get(0)?.value;

it('sends a drawing inserted before its code has loaded', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	insert(a, 'Chair');
	expect(sharedWorkbook(a.doc).parts.models.size).toBe(0);
	await vi.waitFor(() => expect(sharedWorkbook(a.doc).parts.models.size).toBeGreaterThan(0));
	sync(a, b);
	for (const p of [a, b]) {
		expect(names(p)).toEqual(['Chair']);
		expect([...p.errors, ...p.leftOut.filter((value) => value !== 'models.entry')]).toEqual([]);
	}
});

it('keeps edits that could not be sent yet when the code for a drawing arrives', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2, false);
	insert(b, 'Mine');
	b.edit.setCellValue(0, 5, 0, 'kept');
	await loadSharedDrawings();
	insert(a, 'Chair');
	unload();
	sync(a, b);
	await vi.waitFor(() => expect(names(b)).toEqual(['Mine', 'Chair']));
	expect(value(b, 5)).toBe('kept');
	b.gate(true);
	sync(a, b);
	expect([...names(a)].sort()).toEqual(['Chair', 'Mine']);
	expect(value(a, 5)).toBe('kept');
	expect([...a.errors, ...b.errors]).toEqual([]);
});
