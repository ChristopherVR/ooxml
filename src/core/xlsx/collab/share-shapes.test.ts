// Shapes, text boxes, WordArt, connectors and groups in a shared workbook, and their order on the
// sheet with pictures and charts.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { drawingMacro } from '../edit/drawing-macros';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { DrawingAnchor, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const at = (row: number, col: number): DrawingAnchor => ({
	from: { row, col, rowOffset: 0, colOffset: 0 },
	ext: { cx: 900000, cy: 500000 },
});
const STYLE = { fill: 'FF0000', outline: '00FF00', shadow: '0000FF' };

const drawingsOf = (p: Peer | Workbook) =>
	('edit' in p ? p.edit.workbook : p).sheets[0]?.drawings ?? [];
const shapeAt = (p: Peer | Workbook, index: number): ShapeNode => {
	const drawing = drawingsOf(p)[index];
	if (drawing?.kind !== 'unsupported' || !drawing.shape) throw new Error(`No shape at ${index}`);
	return drawing.shape;
};
const names = (p: Peer | Workbook) =>
	drawingsOf(p).map((drawing) =>
		drawing.kind === 'unsupported'
			? drawing.shape?.name
			: drawing.kind === 'image' || drawing.kind === 'chart'
				? drawing.name
				: undefined,
	);

const basics = (edit: EditSession): void => {
	edit.addShape(0, at(1, 1), { kind: 'preset', preset: 'ellipse', name: 'Oval' });
	edit.addShape(0, at(5, 1), { kind: 'textBox', text: 'hello', name: 'Box' });
};
async function fileOf(build: (edit: EditSession) => void): Promise<Uint8Array> {
	const workbook = createWorkbook();
	build(createEditSession(workbook));
	return saveXlsx(workbook);
}
/** Two people who opened the same file. */
async function pair(build: (edit: EditSession) => void = basics): Promise<[Peer, Peer]> {
	const bytes = await fileOf(build);
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(await loadXlsx(bytes), a, 2);
	sync(a, b);
	return [a, b];
}

describe('sharing shapes', () => {
	it('keeps edits to two shapes, and the text and the place of one', async () => {
		const [a, b] = await pair();
		a.edit.setTextBoxText(0, 1, 'from a');
		b.edit.formatDrawing(0, 0, { kind: 'fill', color: 'FF0000' });
		sync(a, b);
		for (const p of [a, b]) {
			expect(shapeAt(p, 1).text?.text).toBe('from a');
			expect(shapeAt(p, 0).fill).toMatchObject({ color: { value: 'FF0000' } });
		}
		a.edit.setTextBoxText(0, 1, 'typed');
		b.edit.setDrawingAnchor(0, 1, at(9, 4));
		sync(a, b);
		for (const p of [a, b]) {
			expect(shapeAt(p, 1).text?.text).toBe('typed');
			expect(drawingsOf(p)[1]?.anchor.from.row).toBe(9);
		}
	});

	it('takes the last of two texts, and a delete over a text written at the same time', async () => {
		const [a, b] = await pair();
		a.edit.setTextBoxText(0, 1, 'one');
		b.edit.setTextBoxText(0, 1, 'two');
		sync(a, b);
		expect(shapeAt(a, 1).text?.text).toBe('two');
		expect(shapeAt(b, 1).text?.text).toBe('two');
		a.edit.deleteDrawing(0, 1);
		b.edit.setTextBoxText(0, 1, 'late');
		sync(a, b);
		expect([names(a), names(b)]).toEqual([['Oval'], ['Oval']]);
		// Undoing the delete brings it back with that text.
		expect(a.room.undo()).toBe(true);
		sync(a, b);
		expect([names(a), names(b)]).toEqual([
			['Oval', 'Box'],
			['Oval', 'Box'],
		]);
		expect(shapeAt(a, 1).text?.text).toBe('late');
	});

	it.each([
		[1, 2],
		[2, 1],
	])('keeps two equal shapes apart that clients %i and %i drew at once', async (first, second) => {
		const bytes = await fileOf(basics);
		const a = peer(await loadXlsx(bytes), undefined, first);
		const b = peer(await loadXlsx(bytes), a, second);
		sync(a, b);
		a.edit.addShape(0, at(2, 5), { kind: 'textBox', text: 'new', name: 'Text' });
		b.edit.addShape(0, at(8, 5), { kind: 'textBox', text: 'new', name: 'Text' });
		sync(a, b);
		for (const [p, other] of [
			[a, b],
			[b, a],
		] as const) {
			p.edit.rotateDrawing(0, 2, 45);
			sync(a, b);
			for (const book of [p, other, await loadXlsx(await saveXlsx(p.edit.workbook))])
				expect([2, 3].map((index) => shapeAt(book, index).rotation ?? 0)).toEqual([
					p === a ? 45 : 90,
					0,
				]);
		}
	});

	it('saves the place of a turned shape that two people resized at once', async () => {
		const [a, b] = await pair();
		a.edit.rotateDrawing(0, 0, 90);
		sync(a, b);
		const box = (rows: number, cols: number): DrawingAnchor => ({
			from: { row: 20, col: 2, rowOffset: 0, colOffset: 0 },
			to: { row: 20 + rows, col: 2 + cols, rowOffset: 0, colOffset: 0 },
		});
		a.edit.setDrawingAnchor(0, 0, box(2, 6));
		b.edit.setDrawingAnchor(0, 0, box(14, 1));
		sync(a, b);
		expect(drawingsOf(a)[0]?.anchor).toEqual(drawingsOf(b)[0]?.anchor);
		for (const p of [a, b])
			expect(drawingsOf(await loadXlsx(await saveXlsx(p.edit.workbook)))[0]?.anchor).toEqual(
				drawingsOf(p)[0]?.anchor,
			);
	});

	it('carries WordArt and saves what the others drew', async () => {
		const [a, b] = await pair();
		a.edit.addWordArt(0, at(8, 1), { text: 'Word', style: STYLE });
		a.edit.addShape(0, at(12, 1), { kind: 'preset', preset: 'line', name: 'Line' });
		sync(a, b);
		expect(shapeAt(b, 2).wordArt).toEqual(STYLE);
		b.edit.editWordArt(0, 2, { text: 'Other', style: { ...STYLE, fill: '112233' } });
		sync(a, b);
		expect(shapeAt(a, 2).text?.text).toBe('Other');
		expect(shapeAt(a, 2).wordArt?.fill).toBe('112233');
		expect(names(await loadXlsx(await saveXlsx(b.edit.workbook)))).toEqual(names(a));
	});

	it('shares one order of pictures and shapes, and groups with a picture in them', async () => {
		const [a, b] = await pair((edit) => {
			basics(edit);
			edit.addImage(0, PNG, 'image/png', at(9, 9), 'Pic');
		});
		a.edit.reorderDrawing(0, 2, -1);
		a.edit.reorderDrawing(0, 1, -1);
		sync(a, b);
		expect(names(b)).toEqual(['Pic', 'Oval', 'Box']);
		b.edit.groupDrawings(0, [0, 1], 'Group');
		sync(a, b);
		expect([names(a), names(b)]).toEqual([
			['Group', 'Box'],
			['Group', 'Box'],
		]);
		const saved = await loadXlsx(await saveXlsx(a.edit.workbook));
		expect(shapeAt(saved, 0).children?.map(({ kind }) => kind)).toEqual(['picture', 'shape']);
		expect(b.room.undo()).toBe(true);
		sync(a, b);
		expect([names(a), names(b)]).toEqual([
			['Pic', 'Oval', 'Box'],
			['Pic', 'Oval', 'Box'],
		]);
	});

	it('moves with rows inserted while someone types in it, and is not sent with cells', async () => {
		const [a, b] = await pair();
		a.edit.insertRows(0, 0, 2);
		b.edit.setTextBoxText(0, 1, 'while rows move');
		sync(a, b);
		for (const p of [a, b]) {
			expect(drawingsOf(p)[1]?.anchor.from.row).toBe(7);
			expect(shapeAt(p, 1).text?.text).toBe('while rows move');
		}
		let writes = 0;
		for (const name of ['xlsx:shapes', 'xlsx:stack'])
			a.doc.getMap(name).observe(() => {
				writes++;
			});
		a.edit.setCellInput(0, 0, 0, 'x');
		a.edit.setColumnWidth(0, [2], 20);
		expect(writes).toBe(0);
	});

	it('brings the shapes of a sheet whose entry came later than they did', async () => {
		const [a, b] = await pair();
		const updates: Uint8Array[] = [];
		a.doc.on('update', (update: Uint8Array) => updates.push(update));
		a.edit.duplicateSheet(0);
		for (const update of updates) Y.applyUpdate(b.doc, update);
		expect(b.edit.workbook.sheets[1]?.drawings).toHaveLength(2);
	});
});

describe('what stays with the peer whose file has it', () => {
	it('never sends a macro, and keeps it when someone else formats the shape', async () => {
		const bytes = await fileOf(basics);
		const mine = await loadXlsx(bytes);
		const oval = mine.sheets[0]?.drawings[0];
		if (oval?.kind !== 'unsupported' || !oval.sourceXml) throw new Error('No source');
		oval.sourceXml = oval.sourceXml.replace('<xdr:sp>', '<xdr:sp macro="[0]!Secret">');
		expect(drawingMacro(oval)).toBe('Secret');
		const a = peer(mine, undefined, 1);
		const b = peer(await loadXlsx(bytes), a, 2);
		sync(a, b);
		expect(JSON.stringify(a.doc.toJSON())).not.toContain('Secret');
		expect(drawingMacro(drawingsOf(b)[0]!)).toBe('');
		b.edit.formatDrawing(0, 0, { kind: 'fill', color: '00FF00' });
		sync(a, b);
		expect(shapeAt(a, 0).fill).toMatchObject({ color: { value: '00FF00' } });
		expect(drawingMacro(drawingsOf(a)[0]!)).toBe('Secret');
	});
});

type Node = { t: unknown[]; [key: string]: unknown };
/** Not deeper than Yjs itself can write. */
const nested = (node: Node): Node => {
	let group: Node = { ...node };
	for (let depth = 0; depth < 500; depth++)
		group = { f: [0, 0, 1, 1], t: ['grpSp', 0], g: [group] };
	return group;
};
const HOSTILE: [string, (node: Node) => unknown][] = [
	['a macro', ({ t, ...node }) => ({ ...node, t: [t[0], { macro: 'Evil' }, ...t.slice(2)] })],
	['an unknown element', ({ t, ...node }) => ({ ...node, t: [...t, ['script', 0]] })],
	['a child that is nothing', (node) => ({ ...node, t: ['sp', 0, null] })],
	['a child that is a number', (node) => ({ ...node, t: ['sp', 0, 5] })],
	[
		'a link to a program',
		({ t, ...node }) => ({ ...node, t: [t[0], { textlink: 'cmd|x!A0' }, ...t.slice(2)] }),
	],
	['markup of its own', (node) => ({ ...node, sourceXml: '<x/>' })],
	['too much text', (node) => ({ ...node, n: 'x'.repeat(2_000_000) })],
	['too many levels', nested],
	['half a frame', (node) => ({ ...node, f: [1, 2, 3] })],
	['nothing', () => null],
];

describe('a shape one person turns while another moves it', () => {
	const box = (row: number): DrawingAnchor => ({
		from: { row, col: 5, rowOffset: 0, colOffset: 0 },
		to: { row: row + 4, col: 10, rowOffset: 0, colOffset: 0 },
	});
	const wide = (p: Peer | Workbook): boolean => {
		const { from, to } = drawingsOf(p)[0]!.anchor;
		return to!.col - from.col > 3;
	};

	it.each([
		[1, 2],
		[2, 1],
	])('keeps its proportions (clients %i and %i)', async (first, second) => {
		const bytes = await fileOf((edit) =>
			edit.addShape(0, box(10), { kind: 'preset', preset: 'rect', name: 'R' }),
		);
		const a = peer(await loadXlsx(bytes), undefined, first);
		const b = peer(await loadXlsx(bytes), a, second);
		sync(a, b);
		for (const [degrees, turned] of [
			[90, true],
			[-90, false],
		] as const) {
			a.edit.rotateDrawing(0, 0, degrees);
			const { from, to } = drawingsOf(b)[0]!.anchor;
			b.edit.setDrawingAnchor(0, 0, {
				from: { ...from, row: from.row + 3 },
				to: { ...to!, row: to!.row + 3 },
			});
			sync(a, b);
			for (const p of [a, b, peer(createWorkbook(), a, 9)])
				for (const book of [p.edit.workbook, await loadXlsx(await saveXlsx(p.edit.workbook))]) {
					expect(shapeAt(book, 0).rotation ?? 0).toBe(turned ? 90 : 0);
					expect(wide(book)).toBe(!turned);
					expect(drawingsOf(book)[0]!.anchor.from).toEqual(drawingsOf(a)[0]!.anchor.from);
				}
		}
	});
});

describe('shapes a peer made up', () => {
	it.each(HOSTILE)('leaves out one with %s', async (_what, change) => {
		const [a, b] = await pair();
		const shapes = a.doc.getMap<{ node: Node }>('xlsx:shapes');
		const key = [...shapes.keys()].find((name) => !name.endsWith('@'));
		const good = shapes.get(key ?? '');
		if (!key || !good) throw new Error('No shape in the room');
		const evil = `${key.split('/')[0]}/evil`;
		a.doc.transact(() => {
			shapes.set(evil, { ...good, node: change(structuredClone(good.node)) as Node });
			a.doc.getMap('xlsx:shapes').set(`${evil}@`, { i: 9, a: at(3, 3) });
		});
		sync(a, b);
		expect(names(b)).toEqual(['Oval', 'Box']);
		expect(b.leftOut).toContain('shapes.entry');
		expect(b.errors).toEqual([]);
		// What this peer cannot read, it does not delete either.
		b.edit.setTextBoxText(0, 1, 'mine');
		expect(b.doc.getMap('xlsx:shapes').has(evil)).toBe(true);
	});
});

describe('the shapes of Excel files', () => {
	const read = (name: string) =>
		new Uint8Array(readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', name)));

	it.each([
		'excel-shapes.xlsx',
		'excel-shape-effects.xlsx',
		'excel-equation-native.xlsx',
		'drawings/excel-nested-group.xlsx',
	])('reach someone who has another file: %s', async (name) => {
		const a = peer(await loadXlsx(read(name)), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		// Relationship ids differ, and the frame of a group on the sheet follows from its anchor.
		const view = (shape: ShapeNode, inGroup = false): unknown => [
			shape.kind,
			shape.name,
			(shape.kind !== 'group' || inGroup) && shape.frame,
			shape.fill?.kind === 'picture' ? shape.fillPicture?.contentType : shape.fill,
			shape.line,
			shape.effects,
			shape.text?.paragraphs,
			(shape.children ?? []).map((child) => view(child, true)),
		];
		const shapes = (p: Peer | Workbook) =>
			drawingsOf(p).flatMap((d) => (d.kind === 'unsupported' && d.shape ? [view(d.shape)] : []));
		expect(shapes(a).length).toBeGreaterThan(0);
		expect(shapes(b)).toEqual(shapes(a));
		expect(shapes(await loadXlsx(await saveXlsx(b.edit.workbook)))).toEqual(
			shapes(await loadXlsx(await saveXlsx(a.edit.workbook))),
		);
	});
});
