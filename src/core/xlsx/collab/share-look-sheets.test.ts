// The background picture of a sheet, the pictures of its header and footer, and the custom views of
// a shared workbook.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

const read = (name: string) =>
	loadXlsx(
		new Uint8Array(readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', name))),
	);
const bookOf = (p: Peer): Workbook => p.edit.workbook;
const saved = async (p: Peer): Promise<Workbook> => loadXlsx(await saveXlsx(bookOf(p)));
const PNG = new Uint8Array(
	Buffer.from(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
		'base64',
	),
);
const bytesOf = (workbook: Workbook, partName: string | undefined) =>
	partName === undefined ? undefined : workbook.source?.parts.get(partName);

function room(): [Peer, Peer] {
	const a = peer(createWorkbook({ sheets: ['One', 'Two'] }), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	sync(a, b);
	return [a, b];
}
async function opened(name: string): Promise<[Peer, Peer]> {
	const a = peer(await read(name), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	sync(a, b);
	return [a, b];
}

describe('sharing the background of a sheet', () => {
	it('shows it to everyone, saves it, and takes it away again', async () => {
		const [a, b] = room();
		a.edit.setSheetBackground(1, { bytes: PNG, contentType: 'image/png' });
		sync(a, b);
		for (const workbook of [bookOf(b), await saved(b)])
			expect(bytesOf(workbook, workbook.sheets[1]?.backgroundPicture?.partName)).toEqual(PNG);
		a.room.undo();
		sync(a, b);
		expect(bookOf(b).sheets[1]?.backgroundPicture).toBeUndefined();
		expect((await saved(b)).sheets[1]?.backgroundPicture).toBeUndefined();
	});

	it('comes back with a sheet that was deleted', () => {
		const [a, b] = room();
		a.edit.setSheetBackground(1, { bytes: PNG, contentType: 'image/png' });
		sync(a, b);
		a.edit.deleteSheet(1);
		sync(a, b);
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) expect(bookOf(p).sheets[1]?.backgroundPicture).toBeDefined();
	});

	it('leaves out one whose bytes are not a picture of the room', () => {
		const [a, b] = room();
		b.doc.getMap('xlsx:look').set(`picture/${b.room.sheetKey(0)}`, { h: '../../secret' });
		sync(a, b);
		expect(bookOf(a).sheets[0]?.backgroundPicture).toBeUndefined();
		expect(a.leftOut).toContain('look.picture');
	});
});

describe('sharing header and footer pictures', () => {
	it('gives those of a file to who joins, also in the file they save', async () => {
		const [a, b] = await opened('excel-header-images.xlsx');
		const view = (workbook: Workbook) =>
			Object.entries(workbook.sheets[0]?.headerFooterImages ?? {})
				.map(([place, image]) => [
					place,
					image.widthPt,
					image.heightPt,
					bytesOf(workbook, image.partName)?.length,
				])
				.sort();
		expect(view(bookOf(a)).length).toBeGreaterThan(0);
		expect(view(bookOf(b))).toEqual(view(bookOf(a)));
		expect(view(await saved(b))).toEqual(view(bookOf(a)));
	});
});

describe('sharing custom views', () => {
	const names = (workbook: Workbook) => (workbook.customViews ?? []).map(({ name }) => name);

	it('gives a view to everyone, who can show it, and deletes it for everyone', async () => {
		const [a, b] = room();
		a.edit.setSheetView(0, { showGridLines: false });
		const guid = a.edit.addCustomView({ name: 'Plain' });
		a.edit.setSheetView(0, { showGridLines: true });
		sync(a, b);
		expect(names(bookOf(b))).toEqual(['Plain']);
		expect(names(await saved(b))).toEqual(['Plain']);
		b.edit.showCustomView(guid);
		sync(a, b);
		expect(bookOf(a).sheets[0]?.view.showGridLines).toBe(false);
		b.edit.deleteCustomView(guid);
		sync(a, b);
		expect(names(bookOf(a))).toEqual([]);
		expect(names(await saved(a))).toEqual([]);
	});

	it('gives those of a file to who joins, and a deleted one does not come back', async () => {
		const [a, b] = await opened('excel-custom-views.xlsx');
		expect(names(bookOf(b)).sort()).toEqual(['Compact', 'Full']);
		const compact = bookOf(b).customViews?.find(({ name }) => name === 'Compact');
		b.edit.deleteCustomView(compact?.guid ?? '');
		sync(a, b);
		for (const p of [a, b]) expect(names(await saved(p))).toEqual(['Full']);
		b.room.undo();
		sync(a, b);
		for (const p of [a, b]) expect(names(await saved(p)).sort()).toEqual(['Compact', 'Full']);
	});

	it('leaves out a view with a setting that is not usable', () => {
		const [a, b] = room();
		b.doc.getMap('xlsx:look').set('view/{9EDFE334-6832-4746-8699-F0DD94A8B14B}', {
			n: 'Bad',
			s: { [b.room.sheetKey(0) ?? '']: { s: { grid: 'yes' }, v: {} } },
		});
		sync(a, b);
		expect(names(bookOf(a))).toEqual([]);
		expect(a.leftOut).toContain('look.view');
	});
});
