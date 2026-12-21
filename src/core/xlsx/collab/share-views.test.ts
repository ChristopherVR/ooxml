import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { readSharedWorkbook } from './adapter';
import { type WorkbookCollabHost, bindWorkbookSession } from './bind';
import { childMap, sharedWorkbook } from './schema';

interface Peer {
	doc: Y.Doc;
	edit: EditSession;
	errors: unknown[];
	leftOut: string[];
}

function peer(workbook: Workbook, from?: Peer): Peer {
	const doc = new Y.Doc();
	if (from) Y.applyUpdate(doc, Y.encodeStateAsUpdate(from.doc));
	const host = {
		doc,
		synced: true,
		canWrite: () => true,
		on: () => () => undefined,
		updatePresence: () => undefined,
		peers: () => [],
	} as unknown as WorkbookCollabHost;
	const edit = createEditSession(workbook, { autoRowHeight: false });
	const errors: unknown[] = [];
	const leftOut: string[] = [];
	bindWorkbookSession(host, edit, {
		onError: (error) => errors.push(error),
		onLeftOut: (values) => leftOut.push(...values.map((v) => `${v.part}.${v.field}`)),
	});
	return { doc, edit, errors, leftOut };
}

function sync(...peers: Peer[]): void {
	for (const a of peers)
		for (const b of peers)
			if (a !== b) Y.applyUpdate(b.doc, Y.encodeStateAsUpdate(a.doc, Y.encodeStateVector(b.doc)));
}

function pair(): [Peer, Peer] {
	const a = peer(createWorkbook({ sheets: ['Sheet1'] }));
	a.edit.setRangeValues(0, { row: 0, col: 0 }, [
		['Kind', 'Amount'],
		['keep', 30],
		['drop', 20],
		['keep', 10],
	]);
	a.edit.setAutoFilter(0, parseRange('A1:B4')!);
	return [a, peer(createWorkbook(), a)];
}

const sheet = (p: Peer) => p.edit.workbook.sheets[0]!;
const hidden = (p: Peer) =>
	[...sheet(p).rowInfo].filter(([, info]) => info.hidden).map(([row]) => row);
const column = (p: Peer, col: number) =>
	[1, 2, 3].map((row) => sheet(p).rows.get(row)?.get(col)?.value);
/** A view with `Kind` filtered to "keep", kept in the list with Default unfiltered. */
function keepView(p: Peer): string {
	p.edit.setFilterCriteria(0, 0, { values: ['keep'] });
	const id = p.edit.saveNamedSheetView(0, 'Keep');
	p.edit.setFilterCriteria(0, 0, undefined);
	return id;
}

describe('sheet views in a shared workbook', () => {
	it('shares the list of views but not which one is shown', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		expect(sheet(b).namedSheetViews?.map((view) => view.name)).toEqual(['Keep']);
		a.edit.showNamedSheetView(0, id);
		sync(a, b);
		expect(hidden(a)).toEqual([2]);
		expect(hidden(b)).toEqual([]);
		expect(hidden({ ...b, edit: createEditSession(readSharedWorkbook(b.doc)) })).toEqual([]);
		b.edit.deleteNamedSheetView(0, id);
		sync(a, b);
		// The view is gone for its user too, who is back in Default.
		expect(sheet(a).activeNamedView).toBeUndefined();
		expect(hidden(a)).toEqual([]);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('keeps a filtered view through edits on both sides', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		a.edit.showNamedSheetView(0, id);
		a.edit.setRangeValues(0, { row: 1, col: 1 }, [[31]]);
		b.edit.setRangeValues(0, { row: 3, col: 0 }, [['drop']]);
		b.edit.setFilterCriteria(0, 1, { values: ['20'] });
		sync(a, b);
		expect(column(b, 1)).toEqual([31, 20, 10]);
		expect(hidden(b)).toEqual([1, 3]);
		expect(sheet(a).activeNamedView?.id).toBe(id);
		// A remote filter is Default's; the view keeps its own criteria.
		expect(sheet(a).autoFilter?.columns).toEqual([{ offset: 0, values: ['keep'] }]);
		a.edit.showNamedSheetView(0);
		sync(a, b);
		expect(hidden(a)).toEqual([1, 3]);
		expect(hidden(b)).toEqual([1, 3]);
	});

	it('maps edits of a sorted view to the shared rows', () => {
		const [a, b] = pair();
		const id = a.edit.saveNamedSheetView(0, 'Sorted');
		a.edit.showNamedSheetView(0, id);
		a.edit.sort(0, parseRange('A1:B4')!, [{ col: 1 }], true);
		sync(a, b);
		expect(column(a, 1)).toEqual([10, 20, 30]);
		expect(column(b, 1)).toEqual([30, 20, 10]);
		a.edit.setRangeValues(0, { row: 1, col: 1 }, [[11]]);
		b.edit.setRangeValues(0, { row: 1, col: 1 }, [[33]]);
		sync(a, b);
		expect(column(b, 1)).toEqual([33, 20, 11]);
		expect(column(a, 1)).toEqual([11, 20, 33]);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('follows rows a collaborator inserts above the view', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		a.edit.showNamedSheetView(0, id);
		b.edit.insertRows(0, 0, 1);
		sync(a, b);
		expect(hidden(b)).toEqual([]);
		expect(sheet(a).activeNamedView).toBeDefined();
		expect(hidden(a)).toEqual([3]);
	});

	it('leaves out a malformed list and keeps the local views', () => {
		const [a, b] = pair();
		keepView(a);
		sync(a, b);
		const sheets = sharedWorkbook(a.doc).sheets;
		const props = childMap(childMap(sheets, [...sheets.keys()][0]!)!, 'props')!;
		props.set('views', [{ id: 'x', name: 'Bad', filters: [{ id: 'f', columns: 'no' }] }]);
		sync(a, b);
		expect(b.leftOut).toEqual(['settings.views']);
		expect(sheet(b).namedSheetViews?.map((view) => view.name)).toEqual(['Keep']);
	});
});
