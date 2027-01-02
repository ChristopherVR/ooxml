// A room with values that cannot be read: those are left out on their own, and only a failure in the
// sheets or their cells stops the work on the workbook.
import { expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { getCell } from '../cells';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type SharedWorkbook, sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

const value = (p: Peer, row: number) => getCell(p.edit.workbook.sheets[0]!, row, 0)?.value;
const pair = (): [Peer, Peer] => {
	const a = peer(createWorkbook(), undefined, 1);
	a.edit.setCellValue(0, 0, 0, 'first');
	a.edit.setDefinedName({ name: 'Foo', formula: 'Sheet1!$A$1' });
	a.edit.createTable(0, { start: { row: 4, col: 4 }, end: { row: 6, col: 5 } }, true);
	return [a, peer(createWorkbook(), a, 2)];
};
/** Writes to the room as a peer that checks nothing. */
function write(to: Peer[], change: (shared: SharedWorkbook) => void): void {
	const doc = new Y.Doc();
	Y.applyUpdate(doc, Y.encodeStateAsUpdate(to[0]!.doc));
	change(sharedWorkbook(doc));
	for (const p of to) Y.applyUpdate(p.doc, Y.encodeStateAsUpdate(doc));
}
const propsOf = ({ sheets }: SharedWorkbook) =>
	([...sheets.values()][0] as Y.Map<unknown>).get('props') as Y.Map<unknown>;

const HOSTILE: [string, string, (shared: SharedWorkbook) => void][] = [
	[
		'default format',
		'styles.default',
		({ meta }) => meta.set('defaultStyle', { toString: 1 } as never),
	],
	['theme fonts', 'look.fonts', ({ look }) => look.set('fonts', ['a', 10n])],
	[
		'format',
		'',
		({ meta, styles }) => styles.set(String(meta.get('defaultStyle')), { font: { size: 1n } }),
	],
	[
		'document property',
		'book.properties.title',
		({ book }) => book.set('props', { title: { toString: 1, big: 1n } }),
	],
	['name', 'names.entry', ({ names }) => names.set('!foo', { n: 'Foo', f: '1', k: 3n })],
	[
		'setting of a sheet',
		'settings.page',
		(shared) => propsOf(shared).set('page', { orientation: 'portrait', big: 1n }),
	],
	[
		'table',
		'tables.entry',
		({ parts }) => {
			const [key, entry] = [...parts.tables.entries()][0] as [string, { d: object }];
			parts.tables.set(key, { ...entry, d: { ...entry.d, big: 1n } });
		},
	],
];

it.each(HOSTILE)('leaves out a %s that no workbook can hold, and work goes on', async (...row) => {
	const [a, b] = pair();
	write([a, b], row[2]);
	a.edit.setCellValue(0, 1, 0, 'second');
	b.edit.setCellValue(0, 2, 0, 'third');
	b.edit.insertRows(0, 10, 1);
	sync(a, b);
	const late = peer(createWorkbook(), a, 3);
	for (const p of [a, b, late]) {
		expect([0, 1, 2].map((at) => value(p, at))).toEqual(['first', 'second', 'third']);
		expect([...p.errors, ...p.unread]).toEqual([]);
		expect((await saveXlsx(p.edit.workbook)).length).toBeGreaterThan(0);
	}
	expect(b.room.undo()).toBe(true);
});

// A format that is missing was never one of its own in the report: its cells get the default one.
it.each(HOSTILE.filter(([name]) => name !== 'format'))(
	'reports a %s it leaves out',
	(_name, field, change) => {
		const [a, b] = pair();
		write([a, b], change);
		expect(b.leftOut).toContain(field);
	},
);

it('reads the honest values that replace those left out', () => {
	const [a, b] = pair();
	write([a, b], (shared) => {
		shared.meta.set('defaultStyle', { toString: 1 } as never);
		shared.look.set('fonts', ['a', 10n]);
		shared.names.set('!foo', { n: 'Foo', f: '1', k: 3n });
	});
	a.edit.setTheme({ majorFont: 'Arial' });
	a.edit.setDefinedName({ name: 'Foo', formula: 'Sheet1!$A$2' });
	sync(a, b);
	expect(b.edit.workbook.theme.majorFont).toBe('Arial');
	expect(b.edit.workbook.definedNames).toEqual([{ name: 'Foo', formula: 'Sheet1!$A$2' }]);
	expect(typeof sharedWorkbook(b.doc).meta.get('defaultStyle')).toBe('string');
});

it('goes on when a listener fails after the room was read', async () => {
	const [a, b] = pair();
	const stop = b.edit.onChange(({ kind }) => {
		if (kind === 'remote') throw new Error('listener');
	});
	a.edit.setCellValue(0, 1, 0, 'second');
	sync(a, b);
	expect(b.errors).toHaveLength(1);
	expect(b.unread).toEqual([]);
	expect(value(b, 1)).toBe('second');
	stop();
	b.edit.setCellValue(0, 2, 0, 'third');
	sync(a, b);
	expect(value(a, 2)).toBe('third');
	expect((await saveXlsx(b.edit.workbook)).length).toBeGreaterThan(0);
});

it('goes on when something fails once before the read', () => {
	const [a, b] = pair();
	const real = b.edit.applyExternal;
	let failed = false;
	vi.spyOn(b.edit, 'applyExternal').mockImplementation((apply) => {
		if (failed) return real(apply);
		failed = true;
		throw new Error('calculation');
	});
	a.edit.setCellValue(0, 1, 0, 'second');
	sync(a, b);
	vi.restoreAllMocks();
	expect([b.errors.length, b.unread.length, value(b, 1)]).toEqual([1, 0, 'second']);
});

it('neither edits nor sends while the sheets cannot be read, but saves what is here', async () => {
	const [a, b] = pair();
	b.edit.setCellValue(0, 3, 0, 'mine');
	const broken = vi.spyOn(b.edit, 'applyExternal').mockImplementation(() => {
		throw new Error('damaged');
	});
	a.edit.setCellValue(0, 1, 0, 'second');
	sync(a, b);
	expect(b.errors.length).toBeGreaterThan(0);
	expect(b.unread).toHaveLength(1);
	expect(() => b.edit.insertRows(0, 0, 1)).toThrow('could not be read');
	const { sheets } = await loadXlsx(await saveXlsx(b.edit.workbook));
	expect([0, 3].map((row) => getCell(sheets[0]!, row, 0)?.value)).toEqual(['first', 'mine']);
	expect([b.room.canUndo(), b.room.undo()]).toEqual([false, false]);
	sync(a, b);
	expect(value(a, 0)).toBe('first');
	broken.mockRestore();
	a.edit.setCellValue(0, 2, 0, 'third');
	sync(a, b);
	expect([0, 1, 2, 3].map((row) => value(b, row))).toEqual(['first', 'second', 'third', 'mine']);
	expect([b.room.canUndo(), b.unread.length]).toEqual([true, 1]);
	b.edit.setCellValue(0, 4, 0, 'fourth');
	sync(a, b);
	expect(value(a, 4)).toBe('fourth');
});

it('can be edited again after leaving a room that could not be read', () => {
	const [a, b] = pair();
	vi.spyOn(b.edit, 'applyExternal').mockImplementation(() => {
		throw new Error('damaged');
	});
	a.edit.setCellValue(0, 1, 0, 'second');
	sync(a, b);
	b.room.dispose();
	vi.restoreAllMocks();
	b.edit.setCellValue(0, 5, 0, 'alone');
	expect(value(b, 5)).toBe('alone');
});
