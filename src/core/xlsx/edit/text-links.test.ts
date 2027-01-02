// A text box that shows a cell (`textlink`) follows it, alone and in a shared workbook.
import { beforeAll, describe, expect, it } from 'vitest';
import { type Peer, peer, sync } from '../collab/test-support/peers';
import type { Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';
import type { EditSession } from './types';

const attributes = (book: Workbook, name: string): string[] =>
	book.sheets.flatMap((sheet) =>
		sheet.drawings.flatMap((drawing) => {
			if (drawing.kind !== 'unsupported') return [];
			const xml = [drawing.sourceXml ?? ''];
			const visit = (node: ShapeNode): void => {
				xml.push(node.sourceShapeXml ?? '');
				node.children?.forEach(visit);
			};
			if (drawing.shape) visit(drawing.shape);
			return [...xml.join('').matchAll(new RegExp(`\\b${name}="([^"]+)"`, 'g'))].map((m) => m[1]!);
		}),
	);
const links = (from: Workbook | Peer) =>
	attributes('edit' in from ? from.edit.workbook : from, 'textlink');
const reloaded = async (book: Workbook) => loadXlsx(await saveXlsx(book));

/** One box linked to A5, a group of one linked to B2 and one to another sheet, and one without. */
let bytes: Uint8Array;
beforeAll(async () => {
	const draft = createEditSession(createWorkbook());
	draft.addSheet('Other');
	const box = (row: number, text: string): number =>
		draft.addShape(
			0,
			{
				from: { row, col: 1, rowOffset: 0, colOffset: 0 },
				to: { row: row + 2, col: 3, rowOffset: 0, colOffset: 0 },
			},
			{ kind: 'textBox', text, name: text },
		);
	['One', 'Two', 'Three', 'None'].forEach((name, n) => box(1 + n * 4, name));
	draft.groupDrawings(0, [1, 2], 'Group');
	const book = await reloaded(draft.workbook);
	const wanted: Record<string, string> = { One: 'Sheet1!$A$5', Two: '$B$2', Three: 'Other!$C$3' };
	for (const drawing of book.sheets[0]!.drawings)
		if (drawing.kind === 'unsupported')
			for (const [name, link] of Object.entries(wanted))
				drawing.sourceXml = (drawing.sourceXml ?? '').replace(
					new RegExp(`<xdr:sp\\b[^>]*>(?=<xdr:nvSpPr><xdr:cNvPr\\b[^>]*name="${name}")`),
					`<xdr:sp macro="[0]!Run${name}" textlink="${link}">`,
				);
	bytes = await saveXlsx(book);
});

describe('the cell a text box is linked to', () => {
	it.each<[string, (edit: EditSession) => unknown, string[]]>([
		['inserted rows', (e) => e.insertRows(0, 0, 2), ['Sheet1!$A$7', '$B$4', 'Other!$C$3']],
		['a deleted row', (e) => e.deleteRows(0, 0, 1), ['Sheet1!$A$4', '$B$1', 'Other!$C$3']],
		['an inserted column', (e) => e.insertColumns(0, 0, 1), ['Sheet1!$B$5', '$C$2', 'Other!$C$3']],
		['rows of its sheet', (e) => e.insertRows(1, 0, 1), ['Sheet1!$A$5', '$B$2', 'Other!$C$4']],
		[
			'a renamed sheet',
			(e) => e.renameSheet(1, 'New one'),
			['Sheet1!$A$5', '$B$2', "'New one'!$C$3"],
		],
		['a cell that moves', (e) => cut(e), ['Sheet1!$D$9', '$B$2', 'Other!$C$3']],
		['a deleted cell', (e) => e.deleteRows(0, 4, 1), ['Sheet1!#REF!', '$B$2', 'Other!$C$3']],
		['a deleted sheet', (e) => e.deleteSheet(1), ['Sheet1!$A$5', '$B$2', '#REF!']],
	])('follows %s, also when saved and undone', async (_what, change, expected) => {
		const book = await loadXlsx(bytes);
		const before = links(book);
		expect(before).toEqual(['Sheet1!$A$5', '$B$2', 'Other!$C$3']);
		const edit = createEditSession(book);
		change(edit);
		expect(links(book)).toEqual(expected);
		expect(links(await reloaded(book))).toEqual(expected);
		edit.undo();
		expect(links(book)).toEqual(before);
		edit.redo();
		expect(links(book)).toEqual(expected);
	});

	it.each<[string, (edit: EditSession) => unknown, string]>([
		['inserted rows', (e) => e.insertRows(1, 0, 1), "'My data'!$C$4"],
		['a name that needs no quotes', (e) => e.renameSheet(1, 'Data'), 'Data!$C$3'],
		['a deleted sheet', (e) => e.deleteSheet(1), '#REF!'],
		[
			'another name and then inserted rows',
			(e) => {
				e.renameSheet(1, 'His data');
				e.insertRows(1, 0, 1);
			},
			"'His data'!$C$4",
		],
	])('follows %s where the name of the sheet has quotes', async (_what, change, expected) => {
		const edit = createEditSession(await loadXlsx(bytes));
		edit.renameSheet(1, 'My data');
		const book = await reloaded(edit.workbook);
		change(createEditSession(book));
		expect(links(book)).toEqual(['Sheet1!$A$5', '$B$2', expected]);
	});

	it('moves for the right shapes of a group in a group, whose macros stay', async () => {
		const inner = createEditSession(await loadXlsx(bytes));
		const at = (name: string) =>
			inner.workbook.sheets[0]!.drawings.findIndex(
				(d) => d.kind === 'unsupported' && d.shape?.name === name,
			);
		inner.groupDrawings(0, [at('Group'), at('None'), at('One')], 'Outer');
		const file = await saveXlsx(inner.workbook);
		const a = peer(await loadXlsx(file), undefined, 1);
		const b = peer(await loadXlsx(file), a, 2);
		const macros = attributes(b.edit.workbook, 'macro');
		expect(macros).toHaveLength(3);
		const before = links(b);
		a.edit.insertRows(0, 0, 2);
		sync(a, b);
		for (const p of [a, b]) {
			expect(links(p).sort()).toEqual(['$B$4', 'Other!$C$3', 'Sheet1!$A$7']);
			expect(attributes(p.edit.workbook, 'macro')).toEqual(macros);
		}
		a.room.undo();
		sync(a, b);
		expect(links(b)).toEqual(before);
		expect(attributes(b.edit.workbook, 'macro')).toEqual(macros);
	});

	it('leaves the contents of a group, or an earlier release would lose its macros', async () => {
		const a = peer(await loadXlsx(bytes), undefined, 1);
		const b = peer(await loadXlsx(bytes), a, 2);
		const map = a.doc.getMap<Record<string, unknown>>('xlsx:shapes');
		const group = [...map.keys()].find((key) => JSON.stringify(map.get(key)).includes('"g":'))!;
		const contents = map.get(group);
		a.edit.insertRows(0, 0, 2);
		expect(map.get(group)).toBe(contents);
		expect(map.get(`${group}~`)).toEqual({ $B$2: '$B$4' });
		// Someone changes the group at the same moment, or later with such a release.
		const index = b.edit.workbook.sheets[0]!.drawings.findIndex(
			(d) => d.kind === 'unsupported' && d.shape?.kind === 'group',
		);
		b.edit.formatDrawing(0, index, { kind: 'altText', text: 'Other text' });
		sync(a, b);
		for (const p of [a, b]) expect(links(p)).toEqual(['Sheet1!$A$7', '$B$4', 'Other!$C$3']);
		expect(JSON.stringify(a.doc.getMap('xlsx:shapes').get(group))).toContain('Other text');
		// What nobody here understands is not applied.
		a.doc.transact(() => map.set(`${group}~`, { $B$2: '[1]Sheet1!A1' }));
		sync(a, b);
		expect(links(b)).toEqual(['Sheet1!$A$7', '$B$2', 'Other!$C$3']);
		expect([b.errors, b.leftOut]).toEqual([[], []]);
	});

	it('moves once for everyone in a room, and keeps the macros of who has them', async () => {
		const a = peer(await loadXlsx(bytes), undefined, 1);
		const b = peer(await loadXlsx(bytes), a, 2);
		const c = peer(createWorkbook(), a, 3);
		sync(a, b, c);
		const written: string[] = [];
		b.doc.getMap('xlsx:shapes').observe((event) => {
			for (const key of event.keysChanged) if (key && !key.endsWith('@')) written.push(key);
		});
		a.edit.insertRows(0, 0, 2);
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(links(p)).toEqual(['Sheet1!$A$7', '$B$4', 'Other!$C$3']);
			expect(links(await reloaded(p.edit.workbook))).toEqual(links(p));
		}
		for (const p of [a, b])
			expect(attributes(p.edit.workbook, 'macro')).toEqual([
				'[0]!RunOne',
				'[0]!RunTwo',
				'[0]!RunThree',
			]);
		expect(attributes(c.edit.workbook, 'macro')).toEqual([]);
		// The shape without a link, and then those no row moves, are not sent again.
		expect(written).toHaveLength(2);
		c.edit.insertRows(0, 40, 1);
		sync(a, b, c);
		expect(written).toHaveLength(2);
		a.room.undo();
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(links(p)).toEqual(['Sheet1!$A$5', '$B$2', 'Other!$C$3']);
			expect([p.errors, p.leftOut]).toEqual([[], []]);
		}
	});
});

/** Cuts A5 and pastes it at D9. */
function cut(edit: EditSession): void {
	const at = { row: 4, col: 0 };
	edit.setCellInput(0, at.row, at.col, 'x');
	edit.paste(0, { row: 8, col: 3 }, edit.cut(0, { start: at, end: at }));
}
