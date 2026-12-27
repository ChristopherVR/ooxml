// The theme, the calculation settings, the outline settings and the named cell styles of a shared
// workbook.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { THEME_EFFECT_PRESETS } from '../../drawingml/theme-effect-presets';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { effectsTree } from '../share/look-effects';
import { outlineOf } from '../share/look-outline';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

const read = (name: string) =>
	loadXlsx(
		new Uint8Array(readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', name))),
	);
const bookOf = (p: Peer): Workbook => p.edit.workbook;
const saved = async (p: Peer): Promise<Workbook> => loadXlsx(await saveXlsx(bookOf(p)));
const GREY = Array.from({ length: 12 }, () => '777777');
const cell = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };

function room(): [Peer, Peer] {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	sync(a, b);
	return [a, b];
}

describe('sharing the look of a workbook', () => {
	it('gives the theme to everyone, also in the file they save', async () => {
		const [a, b] = room();
		a.edit.setTheme({ colors: GREY, majorFont: 'Georgia' });
		sync(a, b);
		expect(bookOf(b).theme).toMatchObject({ colors: GREY, majorFont: 'Georgia' });
		expect((await saved(b)).theme).toMatchObject({ colors: GREY, majorFont: 'Georgia' });
	});

	it('keeps colours of one person and fonts of another, and undoes only the own', () => {
		const [a, b] = room();
		const before = [...bookOf(a).theme.colors];
		a.edit.setTheme({ colors: GREY });
		b.edit.setTheme({ minorFont: 'Verdana' });
		sync(a, b);
		for (const p of [a, b])
			expect(bookOf(p).theme).toMatchObject({ colors: GREY, minorFont: 'Verdana' });
		a.room.undo();
		sync(a, b);
		for (const p of [a, b])
			expect(bookOf(p).theme).toMatchObject({ colors: before, minorFont: 'Verdana' });
	});

	it('carries every built-in set of effects', () => {
		const [a, b] = room();
		for (const { formatScheme } of THEME_EFFECT_PRESETS) {
			a.edit.setTheme({ formatScheme });
			sync(a, b);
			const received = bookOf(b).theme.formatScheme;
			expect(received && effectsTree(received)).toEqual(effectsTree(formatScheme));
		}
	});

	it('shares whether the workbook calculates by itself', async () => {
		const [a, b] = room();
		a.edit.setCalcMode('manual');
		sync(a, b);
		expect(bookOf(b).calcMode).toBe('manual');
		expect((await saved(b)).calcMode).toBe('manual');
		b.edit.setCalcMode('auto');
		sync(a, b);
		expect(bookOf(a).calcMode).toBeUndefined();
	});

	it('gives the outline settings and the iteration of a file to who joins', async () => {
		const file = await read('openpyxl-styles.xlsx');
		file.iterate = { count: 7, delta: 0.5 };
		file.sheets[0]?.preserved.set('source:sheetPr', [
			'<sheetPr xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><outlinePr summaryBelow="0" summaryRight="1"/></sheetPr>',
		]);
		const a = peer(file, undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		sync(a, b);
		const after = await saved(b);
		for (const workbook of [bookOf(b), after]) {
			expect(workbook.iterate).toEqual({ count: 7, delta: 0.5 });
			expect(outlineOf(workbook.sheets[0]!)).toEqual({ summaryBelow: false });
		}
	});

	it('adds a named style for everyone and leaves it when its use is undone', async () => {
		const [a, b] = room();
		a.edit.applyCellStyle(0, [cell], 'Good');
		sync(a, b);
		const names = (workbook: Workbook) => workbook.namedStyles.map(({ name }) => name);
		expect(names(bookOf(b))).toEqual(['Normal', 'Good']);
		expect(names(await saved(b))).toContain('Good');
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) expect(names(bookOf(p))).toContain('Good');
	});

	it('writes none of it again when somebody else changes a cell or a row', async () => {
		const a = peer(await read('openpyxl-styles.xlsx'), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		sync(a, b);
		const before = JSON.stringify(b.doc.getMap('xlsx:look').toJSON());
		b.edit.setCellInput(0, 40, 40, 'x');
		b.edit.insertRows(0, 30, 1);
		expect(JSON.stringify(b.doc.getMap('xlsx:look').toJSON())).toBe(before);
	});

	it.each([
		['colors', ['zz']],
		['colors', Array.from({ length: 12 }, () => '<a/>aa')],
		['fonts', ['a\u0000', '']],
		['fonts', ['one']],
		['effects', '<a:fmtScheme/>'],
		['effects', ['fmtScheme', 0, ['script', 0]]],
		['calc', { m: 'never' }],
		['calc', { i: [1e9, 1] }],
	])('leaves out %s that are not usable', (key, value) => {
		const [a, b] = room();
		const { theme, calcMode, iterate } = bookOf(a);
		b.doc.getMap('xlsx:look').set(key, value);
		sync(a, b);
		expect(bookOf(a)).toMatchObject({ theme });
		expect([bookOf(a).calcMode, bookOf(a).iterate]).toEqual([calcMode, iterate]);
		expect(a.leftOut).toContain(`look.${key}`);
	});

	it('leaves out a named style that is no format or goes by another name', () => {
		const [a, b] = room();
		const styles = b.doc.getMap('xlsx:styles');
		styles.set('n:evil', { n: 'Evil', s: { font: 1 } });
		styles.set('n:other', { n: 'Evil', s: structuredClone(bookOf(b).styles[0]) });
		sync(a, b);
		expect(bookOf(a).namedStyles.map(({ name }) => name)).toEqual(['Normal']);
	});
});
