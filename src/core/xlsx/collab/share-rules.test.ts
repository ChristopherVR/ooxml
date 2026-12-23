// The order of the conditional rules of a room, with those that stay in a package as read.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { parseRange } from '../address';
import type { ConditionalFormat, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const idOf = (n: number) => `{11111111-2222-3333-4444-55555555555${n}}`;
const kept = (priority: number, value: number) =>
	`<x14:conditionalFormatting><x14:cfRule type="expression" priority="${priority}" id="${idOf(priority)}"><xm:f>Other!A1&gt;${value}</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting>`;
const above = (value: string, priority = 1): ConditionalFormat => ({
	ranges: [parseRange('F1:F9')!],
	rules: [{ type: 'cellIs', operator: 'greaterThan', formulas: [value], style: {}, priority }],
});

const asRead = { [idOf(1)]: [1, 1], [idOf(4)]: [4, 4] };

/** A file whose first rule stays in the package as read, and whose second one the editor holds. */
async function file(): Promise<Workbook> {
	const workbook = createWorkbook({ sheets: ['Sheet1', 'Other'] });
	const [sheet] = workbook.sheets;
	sheet!.preserved.set('extLst', [
		`<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:xm="${XM}">${kept(1, 0)}${kept(4, 9)}</x14:conditionalFormattings></ext></extLst>`,
	]);
	sheet!.conditionalFormats = [above('10', 2)];
	const loaded = await loadXlsx(await saveXlsx(workbook));
	expect(loaded.sheets[0]!.keptRules).toEqual(asRead);
	return loaded;
}

const sheetOf = (p: Peer) => p.edit.workbook.sheets[0]!;
/** The rules by priority: the value each compares with, and `kept` for those of the package. */
const order = (p: Peer): string[] => {
	const { conditionalFormats, keptRules = {} } = sheetOf(p);
	return [
		...conditionalFormats.flatMap(({ rules }) =>
			rules.map((rule) => ({
				at: rule.priority,
				text: rule.type === 'cellIs' ? rule.formulas[0]! : rule.type,
			})),
		),
		...Object.entries(keptRules).map(([id, [, at]]) => ({ at, text: `kept ${id.at(-2)}` })),
	]
		.sort((a, b) => a.at - b.at)
		.map(({ text }) => text);
};
/** The same as the saved sheet says. */
async function savedOrder(p: Peer): Promise<string[]> {
	const zip = await JSZip.loadAsync(await saveXlsx(p.edit.workbook));
	const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
	return [...xml.matchAll(/<(?:x14:)?cfRule [^>]*priority="(\d+)"[^>]*><(?:formula|xm:f)>([^<]*)/g)]
		.sort((a, b) => Number(a[1]) - Number(b[1]))
		.map(([, , formula]) => formula!);
}

describe('the rules a package keeps as read', () => {
	it.each([
		[1, 2],
		[2, 1],
	])('go back with the others when rules are undone (%i, %i)', async (first, second) => {
		const a = peer(await file(), undefined, first);
		const b = peer(await file(), a, second);
		const before = ['kept 1', '10', 'kept 4'];
		expect(order(a)).toEqual(before);
		a.edit.addConditionalFormat(0, above('5'));
		a.edit.addConditionalFormat(0, above('6'));
		sync(a, b);
		for (const p of [a, b]) {
			expect(order(p)).toEqual(['6', '5', ...before]);
			expect(await savedOrder(p)).toEqual(['6', '5', 'Other!A1&gt;0', '10', 'Other!A1&gt;9']);
		}
		a.room.undo();
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(order(p)).toEqual(before);
			expect(await savedOrder(p)).toEqual(['Other!A1&gt;0', '10', 'Other!A1&gt;9']);
			expect(sheetOf(p).keptRules).toEqual(asRead);
		}
		a.room.redo();
		sync(a, b);
		for (const p of [a, b]) expect(order(p)).toEqual(['5', ...before]);
		expect([...a.errors, ...b.errors, ...a.leftOut, ...b.leftOut]).toEqual([]);
	});

	it('are numbered by someone whose package does not have them', async () => {
		const a = peer(await file(), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		b.edit.addConditionalFormat(0, above('5'));
		const order5 = ['5', 'kept 1', '10', 'kept 4'];
		sync(a, b);
		for (const p of [a, b]) expect(order(p)).toEqual(order5);
		expect(await savedOrder(a)).toEqual(['5', 'Other!A1&gt;0', '10', 'Other!A1&gt;9']);
		expect(await savedOrder(b)).toEqual(['5', '10']);
		// A rule moved down passes the ones it is shown without too.
		b.edit.setConditionalRulePriority(0, 1, 0, 2);
		sync(a, b);
		expect(order(a)).toEqual(order(b));
	});

	it.each([
		[1, 2],
		[2, 1],
	])('are the same ones in a file that was saved in between (%i, %i)', async (first, second) => {
		const a = peer(await file(), undefined, first);
		a.edit.addConditionalFormat(0, above('5'));
		// The numbers its rules were read with are those that other rules had in the first file.
		const b = peer(await loadXlsx(await saveXlsx(a.edit.workbook)), a, second);
		const both = ['5', 'kept 1', '10', 'kept 4'];
		for (const p of [a, b]) expect(order(p)).toEqual(both);
		for (const [p, text] of [
			[a, '6'],
			[b, '7'],
		] as const) {
			p.edit.addConditionalFormat(0, above(text));
			sync(a, b);
			both.unshift(text);
			for (const q of [a, b]) {
				expect(order(q)).toEqual(both);
				expect(await savedOrder(q)).toEqual(
					both.map((rule) =>
						rule.startsWith('kept') ? `Other!A1&gt;${rule.endsWith('1') ? 0 : 9}` : rule,
					),
				);
			}
		}
		b.room.undo();
		sync(a, b);
		for (const p of [a, b]) expect(order(p)).toEqual(both.slice(1));
		expect(await savedOrder(b)).toEqual(await savedOrder(a));
	});

	it('keep their place when the numbers of a peer cannot be read', async () => {
		const a = peer(await file(), undefined, 1);
		const b = peer(await file(), a, 2);
		const { sheets } = sharedWorkbook(a.doc);
		const props = (sheets.get(a.room.sheetKey(0)!) as Y.Map<unknown>).get(
			'props',
		) as Y.Map<unknown>;
		for (const bad of [[1], { 1: 'x' }, { 1: -1 }, { 1: null }, { x: 1 }, { 1: [1, 2] }, 'x']) {
			a.doc.transact(() => props.set('kept', bad), 'other program');
			sync(a, b);
			expect(sheetOf(b).keptRules).toEqual(asRead);
			expect(b.leftOut.splice(0)).toEqual(['settings.kept']);
		}
	});
});
