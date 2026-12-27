// SmartArt in a shared workbook: texts, tree, layout and colours travel; the definitions are the
// built-in ones each peer has, loaded when the first diagram of someone else arrives.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import {
	BUILTIN_SMARTART_LAYOUTS,
	loadBuiltinSmartArtLayoutXml,
	loadBuiltinSmartArtStyleDefinitionXml,
} from 'ooxml-core/diagram/builtin';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import type { DrawingAnchor, SmartArtObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { loadXlsxSmartArtEngine } from '../smart-art-engine';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

let bytes: Uint8Array;
beforeAll(async () => {
	await loadXlsxSmartArtEngine();
	bytes = new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-smartart.xlsx')),
	);
});

const diagrams = (p: Peer | Workbook): SmartArtObject[] =>
	(('edit' in p ? p.edit.workbook : p).sheets[0]?.drawings ?? []).filter(
		(d): d is SmartArtObject => d.kind === 'smartArt',
	);
const only = (p: Peer | Workbook): SmartArtObject => {
	const [diagram] = diagrams(p);
	if (!diagram) throw new Error('No SmartArt');
	return diagram;
};
const texts = (p: Peer | Workbook): string =>
	only(p)
		.nodes.map((node) => node.text)
		.join('/');
const at = (p: Peer): number => p.edit.workbook.sheets[0]?.drawings.indexOf(only(p)) ?? -1;
const saved = async (p: Peer): Promise<Workbook> => loadXlsx(await saveXlsx(p.edit.workbook));
const place = (row: number, col: number): DrawingAnchor => ({
	from: { row, col, rowOffset: 0, colOffset: 0 },
	to: { row: row + 8, col: col + 4, rowOffset: 0, colOffset: 0 },
});
const other = BUILTIN_SMARTART_LAYOUTS[20]!;
const definitions = () => ({
	layoutId: other.id,
	family: undefined,
	layoutXml: loadBuiltinSmartArtLayoutXml(other.id),
});

async function room(): Promise<[Peer, Peer, Peer]> {
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const c = peer(await loadXlsx(bytes), a, 3);
	sync(a, b, c);
	await vi.waitFor(() => expect(diagrams(b)).toHaveLength(1));
	return [a, b, c];
}

describe('sharing SmartArt', () => {
	it('reaches someone who has another file, with nothing reported missing', async () => {
		const [a, b] = await room();
		expect(texts(b)).toBe('Plan/Build/Ship');
		expect(b.leftOut).toEqual([]);
		expect(only(b).layoutId).toBe(only(a).layoutId);
		expect(texts(await saved(b))).toBe('Plan/Build/Ship');
	});

	it('keeps the frame of the file when someone else changes a text or the layout', async () => {
		const [a, b, c] = await room();
		b.edit.editSmartArt(0, at(b), { kind: 'text', nodeId: only(b).nodes[1]!.id, text: 'Test' });
		sync(a, b, c);
		c.edit.changeSmartArtLayout(0, at(c), definitions());
		sync(a, b, c);
		for (const p of [a, b, c])
			for (const book of [p.edit.workbook, await saved(p)]) {
				expect(texts(book)).toBe('Plan/Test/Ship');
				expect(only(book).layoutId).toBe(other.id);
			}
		expect(only(a).inserted).toBeUndefined();
		expect(only(a).sourceXml).not.toBe('');
		c.room.undo();
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(only(p).layoutId).not.toBe(other.id);
			expect(texts(p)).toBe('Plan/Test/Ship');
			expect(p.errors).toEqual([]);
		}
	});

	it('keeps a move and a new text made at the same moment', async () => {
		const [a, b] = await room();
		a.edit.setDrawingAnchor(0, at(a), place(9, 9));
		b.edit.editSmartArt(0, at(b), {
			kind: 'add',
			nodeId: only(b).nodes[2]!.id,
			position: 'after',
			text: 'More',
		});
		sync(a, b);
		for (const p of [a, b]) {
			expect(only(p).anchor.from).toMatchObject({ row: 9, col: 9 });
			expect(texts(p)).toBe('Plan/Build/Ship/More');
		}
	});

	it('hides, deletes and brings back a diagram of someone else', async () => {
		const [a, b, c] = await room();
		b.edit.setDrawingHidden(0, at(b), true);
		sync(a, b, c);
		for (const p of [a, b, c])
			for (const book of [p.edit.workbook, await saved(p)]) expect(only(book).hidden).toBe(true);
		b.edit.deleteDrawing(0, at(b));
		sync(a, b, c);
		for (const p of [a, b, c]) expect(diagrams(p)).toEqual([]);
		b.room.undo();
		sync(a, b, c);
		for (const p of [a, b, c]) expect(diagrams(await saved(p))).toHaveLength(1);
	});

	it('comes into a room an older build left without any', async () => {
		const old = peer(await loadXlsx(bytes), undefined, 9);
		old.room.dispose();
		const shared = sharedWorkbook(old.doc);
		old.doc.transact(() => {
			shared.meta.delete('diagrams');
			shared.parts.diagrams.clear();
		});
		const a = peer(await loadXlsx(bytes), old, 1);
		const b = peer(createWorkbook(), old, 2);
		b.edit.setCellInput(0, 30, 0, 'typed');
		sync(a, b);
		a.edit.setCellInput(0, 31, 0, 'too');
		sync(a, b);
		await vi.waitFor(() => expect(diagrams(b)).toHaveLength(1));
		expect(diagrams(a)).toHaveLength(1);
		expect(texts(b)).toBe('Plan/Build/Ship');
	});

	it('shares an inserted diagram while someone inserts rows', async () => {
		const [a, b, c] = await room();
		const { colorsId = '', quickStyleId = '' } = only(b);
		a.edit.insertSmartArt(0, {
			...definitions(),
			anchor: place(1, 6),
			colorsId,
			colorsXml: loadBuiltinSmartArtStyleDefinitionXml('colors', colorsId),
			quickStyleId,
			quickStyleXml: loadBuiltinSmartArtStyleDefinitionXml('style', quickStyleId),
			items: ['q', 'w'],
		});
		b.edit.insertRows(0, 0, 3);
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(diagrams(p)).toHaveLength(2);
			expect(diagrams(await saved(p))).toHaveLength(2);
			expect(p.errors).toEqual([]);
		}
	});
});

const HOSTILE: [string, object][] = [
	['a layout nobody has', { layoutId: 'urn:evil/layout' }],
	['no layout id', { layoutId: '__proto__' }],
	['markup', { sourceXml: '<a/>' }],
	['definitions', { definitions: { layout: '<x/>' } }],
	['a text below itself', { nodes: [{ id: 'a', text: 'x', parentId: 'a' }] }],
	['one id twice', { nodes: ['x', 'y'].map((text) => ({ id: 'a', text })) }],
	[
		'too many texts',
		{ nodes: Array.from({ length: 2001 }, (_, n) => ({ id: `n${n}`, text: '' })) },
	],
];

describe('SmartArt a peer made up', () => {
	it.each(HOSTILE)('leaves out one with %s', async (_what, change) => {
		const [a, b] = await room();
		const map = a.doc.getMap<object>('xlsx:diagrams');
		const key = [...map.keys()].find((name) => !name.endsWith('@')) ?? '';
		const evil = `${key.split('/')[0]}/evil`;
		a.doc.transact(() => {
			map.set(evil, { ...map.get(key), name: 'Evil', ...change });
			map.set(`${evil}@`, map.get(`${key}@`) ?? {});
		});
		sync(a, b);
		expect(diagrams(b)).toHaveLength(1);
		expect(b.leftOut).toContain('diagrams.entry');
		expect(b.errors).toEqual([]);
	});
});
