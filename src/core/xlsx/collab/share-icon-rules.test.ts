// Icon rules with a threshold on another sheet in a room. Earlier releases keep them in the package
// as read, so they travel in a list of their own (`isLateFormat`), which such a release ignores.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { parseRange } from '../address';
import type { ConditionalFormat, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { ALL_RULES, sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

const ID = '{11111111-2222-4333-8444-555555555555}';
const above = (value: string, priority = 1): ConditionalFormat => ({
	ranges: [parseRange('F1:F9')!],
	rules: [{ type: 'cellIs', operator: 'greaterThan', formulas: [value], style: {}, priority }],
});
const lights = (limit: string): ConditionalFormat => ({
	ranges: [parseRange('A1:A3')!],
	rules: [
		{
			type: 'iconSet',
			iconSet: '3TrafficLights1',
			thresholds: [
				{ type: 'percent', value: '0' },
				{ type: 'num', value: '40' },
				{ type: 'num', value: limit },
			],
			priority: 2,
			extensionId: ID,
		},
	],
});

/** A file with a rule above the icons and one below them. */
async function file(limit = 'Limits!$A$1'): Promise<Workbook> {
	const workbook = createWorkbook({ sheets: ['Data', 'Limits'] });
	workbook.sheets[0]!.conditionalFormats = [above('10'), above('30', 3), lights(limit)];
	return loadXlsx(await saveXlsx(workbook));
}

const sheetOf = (p: Peer) => p.edit.workbook.sheets[0]!;
/** The rules by priority: what each compares with, or the last limit of the icons. */
const order = (p: Peer): (string | undefined)[] =>
	sheetOf(p)
		.conditionalFormats.flatMap(({ rules }) => rules)
		.sort((a, b) => a.priority - b.priority)
		.map((rule) =>
			rule.type === 'cellIs'
				? rule.formulas[0]
				: rule.type === 'iconSet'
					? rule.thresholds[2]!.value
					: rule.type,
		);
const iconsAt = (p: Peer): number =>
	sheetOf(p).conditionalFormats.findIndex(({ rules }) => rules[0]!.type === 'iconSet');
async function savedIcons(p: Peer): Promise<string[]> {
	const zip = await JSZip.loadAsync(await saveXlsx(p.edit.workbook));
	const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
	return [...xml.matchAll(/<((?:x14:)?cfRule) [^>]*type="iconSet"/g)].map(([, name]) => name!);
}
const listed = ({ doc }: Peer, part: 'cf' | 'rules') =>
	[...sharedWorkbook(doc).parts[part].values()].map((entry) => JSON.stringify(entry));
const propsOf = ({ doc }: Peer) =>
	([...sharedWorkbook(doc).sheets.values()][0] as Y.Map<unknown>).get('props') as Y.Map<unknown>;
const problems = (...peers: Peer[]) => peers.flatMap((p) => [...p.errors, ...p.leftOut]);

describe('an icon rule with a threshold on another sheet in a room', () => {
	it.each([
		[1, 2],
		[2, 1],
	])('is one rule for everybody, edited and undone (%i, %i)', async (first, second) => {
		const a = peer(await file(), undefined, first);
		const b = peer(await file(), a, second);
		const c = peer(createWorkbook(), a, 3);
		const all = [a, b, c];
		for (const p of all) {
			expect(order(p)).toEqual(['10', 'Limits!$A$1', '30']);
			expect(await savedIcons(p)).toEqual(['x14:cfRule']);
		}
		expect(listed(a, 'rules')).toHaveLength(1);
		expect(listed(a, 'cf').join()).not.toContain('iconSet');

		c.edit.addConditionalFormat(0, above('5'));
		sync(...all);
		b.edit.renameSheet(1, 'Bounds');
		sync(...all);
		for (const p of all) expect(order(p)).toEqual(['5', '10', 'Bounds!$A$1', '30']);

		// Without the reference it is a plain rule for everybody.
		c.edit.replaceConditionalFormat(0, iconsAt(c), lights('70'));
		sync(...all);
		for (const p of all) {
			expect(order(p)).toContain('70');
			expect(await savedIcons(p)).toEqual(['cfRule']);
		}
		c.room.undo();
		sync(...all);
		for (const p of all) expect(order(p)).toEqual(['5', '10', 'Bounds!$A$1', '30']);

		a.edit.clearConditionalFormats(0, parseRange('A1:A3')!);
		sync(...all);
		for (const p of all) expect(order(p)).toEqual(['5', '10', '30']);
		a.room.undo();
		sync(...all);
		for (const p of all) expect(order(p)).toEqual(['5', '10', 'Bounds!$A$1', '30']);
		expect(problems(...all)).toEqual([]);
	});

	it.each([
		[1, 2],
		[2, 1],
	])('stays one rule when the reference goes and comes (%i, %i)', async (first, second) => {
		const two = async (limit?: string): Promise<[Peer, Peer]> => {
			const a = peer(await file(limit), undefined, first);
			return [a, peer(await file(limit), a, second)];
		};
		const setLimit = (p: Peer, value: string) =>
			p.edit.replaceConditionalFormat(0, iconsAt(p), lights(value));
		const agree = (a: Peer, b: Peer, ...limits: string[]) => {
			sync(a, b);
			expect(sheetOf(a).conditionalFormats).toEqual(sheetOf(b).conditionalFormats);
			const icons = order(a).filter((text) => !/^\d\d?$/.test(text!) || text === '70');
			expect(icons).toHaveLength(1);
			expect(limits).toContain(icons[0]);
			expect(problems(a, b)).toEqual([]);
		};

		// An undo after somebody else gave the rule another number.
		let [a, b] = await two();
		setLimit(a, '70');
		sync(a, b);
		b.edit.addConditionalFormat(0, above('5'));
		sync(a, b);
		a.room.undo();
		agree(a, b, '70');

		// At the same time as a rule that gives it another number, and as another limit.
		[a, b] = await two();
		setLimit(a, '70');
		b.edit.addConditionalFormat(0, above('5'));
		agree(a, b, '70', 'Limits!$A$1');
		[a, b] = await two();
		setLimit(a, '70');
		setLimit(b, 'Limits!$C$1');
		agree(a, b, '70', 'Limits!$C$1');

		// A plain rule gets the reference, which moves its entry to the other list.
		[a, b] = await two('70');
		setLimit(a, 'Limits!$A$1');
		b.edit.addConditionalFormat(0, above('5'));
		agree(a, b, 'Limits!$A$1');
		b.edit.addConditionalFormat(0, above('6'));
		agree(a, b, 'Limits!$A$1');
		expect(listed(a, 'cf').join()).not.toContain('iconSet');
	});

	it('leaves a rule of this kind that an earlier release made in the list that one reads', async () => {
		// That release writes it as a plain rule, without an id.
		const plain = async (): Promise<Workbook> => {
			const zip = await JSZip.loadAsync(await saveXlsx(await file('70')));
			const path = 'xl/worksheets/sheet1.xml';
			const xml = await zip.file(path)!.async('string');
			zip.file(path, xml.replace('type="num" val="70"', 'type="formula" val="Limits!$A$1"'));
			return loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		};
		const old = peer(await plain(), undefined, 9);
		old.room.dispose();
		const shared = sharedWorkbook(old.doc);
		old.doc.transact(() => {
			shared.meta.delete('rules');
			shared.meta.delete(ALL_RULES);
			for (const [key, entry] of shared.parts.rules) shared.parts.cf.set(key, entry);
			shared.parts.rules.clear();
		});
		const a = peer(await plain(), old, 1);
		const b = peer(await plain(), old, 2);
		sync(a, b);
		sync(a, b);
		const inCf = () => listed(a, 'cf').filter((entry) => entry.includes('iconSet'));
		const check = (limit: string) => {
			for (const p of [a, b]) {
				expect(order(p)).toEqual(['10', limit, '30']);
				expect(listed(p, 'rules')).toEqual([]);
			}
			expect(inCf()).toHaveLength(1);
		};
		check('Limits!$A$1');
		a.edit.insertRows(0, 0, 1);
		sync(a, b);
		check('Limits!$A$1');
		expect(inCf()[0]).toContain('"row":1');
		b.edit.replaceConditionalFormat(0, iconsAt(b), lights('Limits!$B$1'));
		sync(a, b);
		check('Limits!$B$1');
		expect(problems(a, b)).toEqual([]);
	});

	it('is added once to a room of an earlier release by those who have it', async () => {
		const old = peer(await file(), undefined, 9);
		// Someone of this build would bring the list back.
		old.room.dispose();
		const shared = sharedWorkbook(old.doc);
		old.doc.transact(() => {
			shared.meta.delete('rules');
			shared.meta.delete(ALL_RULES);
			shared.parts.rules.clear();
		});
		const a = peer(await file(), old, 1);
		const b = peer(await file(), old, 2);
		const reader = peer(await file(), old, 4, false);
		expect(order(reader)).toEqual(['10', 'Limits!$A$1', '30']);
		expect(sharedWorkbook(reader.doc).meta.get('rules')).toBeUndefined();
		sync(a, b, reader);
		sync(a, b, reader);
		for (const p of [a, b, reader]) {
			expect(order(p)).toEqual(['10', 'Limits!$A$1', '30']);
			expect(listed(p, 'rules')).toHaveLength(1);
			expect(listed(p, 'cf').join()).not.toContain('iconSet');
		}
		expect(a.room.canUndo()).toBe(false);
		expect(problems(a, b, reader)).toEqual([]);
	});

	it.each(['undone', 'deleted'])(
		'of a file stays when one that was added to a room of an earlier release is %s',
		async (how) => {
			const old = peer(await file(), undefined, 9);
			old.room.dispose();
			const shared = sharedWorkbook(old.doc);
			old.doc.transact(() => {
				shared.meta.delete('rules');
				shared.meta.delete(ALL_RULES);
				shared.parts.rules.clear();
			});
			const a = peer(createWorkbook(), old, 1);
			a.edit.addConditionalFormat(0, lights('Limits!$C$1'));
			if (how === 'undone') a.room.undo();
			else a.edit.removeConditionalFormat(0, iconsAt(a));
			expect(sharedWorkbook(a.doc).meta.get('rules')).toBe(1);
			expect(listed(a, 'rules')).toEqual([]);
			const reader = peer(await file(), a, 4, false);
			const b = peer(await file(), a, 2);
			const c = peer(await file(), a, 3);
			for (const p of [reader, b, c]) expect(order(p)).toEqual(['10', 'Limits!$A$1', '30']);
			sync(a, b, c, reader);
			sync(a, b, c, reader);
			for (const p of [a, b, c, reader]) {
				expect(order(p)).toEqual(['10', 'Limits!$A$1', '30']);
				expect(listed(p, 'rules')).toHaveLength(1);
				expect(problems(p)).toEqual([]);
			}
		},
	);

	it('of a file goes when the room it joins has had the list from its start', async () => {
		const a = peer(await file(), undefined, 1);
		a.edit.removeConditionalFormat(0, iconsAt(a));
		const b = peer(await file(), a, 2);
		sync(a, b);
		for (const p of [a, b]) expect(order(p)).toEqual(['10', '30']);
	});

	it('follows the number an earlier release gives it among the rules it reads', async () => {
		const a = peer(await file(), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		// Such a release finds it in its own package, under this number.
		expect(propsOf(a).get('kept')).toEqual({ [ID]: 2 });
		a.doc.transact(() => propsOf(a).set('kept', { [ID]: 7 }), 'an earlier release');
		sync(a, b);
		for (const p of [a, b]) {
			expect(order(p)).toEqual(['10', '30', 'Limits!$A$1']);
			expect(sheetOf(p).keptRules ?? {}).toEqual({});
		}
		// Undone there: the number of the rule itself counts again, for everybody alike.
		a.doc.transact(() => propsOf(a).delete('kept'), 'an earlier release');
		sync(a, b);
		for (const p of [a, b]) expect(order(p)).toEqual(['10', 'Limits!$A$1', '30']);
		expect(problems(a, b)).toEqual([]);
	});

	it('is left out when a peer sends it without what drawing it reads', async () => {
		const a = peer(await file(), undefined, 1);
		const { rules } = sharedWorkbook(a.doc).parts;
		const [[key, entry]] = [...rules.entries()] as [[string, { i: number; d: object }]];
		a.doc.transact(
			() => rules.set(key, { ...entry, d: { ...entry.d, rules: [{ type: 'iconSet' }] } }),
			'someone else',
		);
		const b = peer(createWorkbook(), a, 2);
		expect(order(b)).toEqual(['10', '30']);
		expect(b.errors).toEqual([]);

		// Nor with a number that `kept` cannot hold.
		const { d } = entry as { d: ConditionalFormat };
		for (const priority of [0, -1, 1.5]) {
			const rule = { ...d.rules[0], priority };
			a.doc.transact(
				() => rules.set(key, { ...entry, d: { ...d, rules: [rule] } }),
				'someone else',
			);
			expect(order(peer(createWorkbook(), a, 3))).toEqual(['10', '30']);
		}
	});
});
