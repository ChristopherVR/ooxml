// The linguistic text order against what native Excel recorded: Data > Sort on a list of 130
// texts (ascending, descending and case sensitive), and the `<` matrix of that list and of lists
// of characters (symbols, accents, letters, hyphens and dashes). See text-compare.ts and the
// recorders in scripts/office/xlsx/record-xlsx-text-*.ps1.
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { compareText } from './text-compare';

interface Recorded {
	sort: { input: string[]; ascending: string[]; descending: string[]; ascendingCase: string[] };
	lists: Record<string, { items: string[]; less?: string[]; equalToPrevious?: string }>;
}

const recorded = JSON.parse(
	readFileSync(
		fileURLToPath(new URL('../__fixtures__/excel-text-order.json', import.meta.url)),
		'utf8',
	),
) as Recorded;

const show = (text: string): string =>
	[...text].map((c) => (c >= ' ' && c <= '~' ? c : `U+${c.codePointAt(0)!.toString(16)}`)).join('');

describe('Excel text order', () => {
	const { input, ascending, descending, ascendingCase } = recorded.sort;

	it('sorts the recorded list as Data > Sort does', () => {
		expect([...input].sort((a, b) => compareText(a, b)).map(show)).toEqual(ascending.map(show));
	});

	it('keeps equal texts in their order when descending', () => {
		expect([...input].sort((a, b) => compareText(b, a)).map(show)).toEqual(descending.map(show));
	});

	it('puts lower case first when case sensitive', () => {
		expect([...input].sort((a, b) => compareText(a, b, true)).map(show)).toEqual(
			ascendingCase.map(show),
		);
	});

	describe.each(Object.keys(recorded.lists))('pairs of the %s list', (name) => {
		const { items, equalToPrevious } = recorded.lists[name]!;
		// Lists recorded as a ranking: the position of each item, equal to the previous when flagged.
		let rank = 0;
		const ranks = items.map((_, k) => (equalToPrevious?.[k] === '1' ? rank : ++rank));
		const less = recorded.lists[name]!.less;
		it('order every pair as Excel does', () => {
			const wrong: string[] = [];
			for (let i = 0; i < items.length; i++)
				for (let j = i + 1; j < items.length; j++) {
					const excel = less
						? less[i]![j] === '1'
							? -1
							: less[j]![i] === '1'
								? 1
								: 0
						: Math.sign(ranks[i]! - ranks[j]!);
					const mine = Math.sign(compareText(items[i]!, items[j]!));
					if (excel !== mine)
						wrong.push(`${show(items[i]!)} vs ${show(items[j]!)}: ${excel} not ${mine}`);
				}
			expect(wrong).toEqual([]);
		});
	});

	it('keeps kana apart from Armenian and other scripts', () => {
		expect(compareText('ひ', 'ա')).not.toBe(0);
		expect(compareText('ա', 'ひ')).toBeLessThan(0);
		// No two distinct letters of a broad sample of scripts tie at the primary level.
		const sample: string[] = [];
		for (const [from, to] of [
			[0x3b1, 0x3c9],
			[0x430, 0x44f],
			[0x531, 0x556],
			[0x561, 0x586],
			[0x5d0, 0x5ea],
			[0x627, 0x64a],
			[0x3041, 0x3096],
			[0x4e00, 0x4e40],
			[0xac00, 0xac40],
		] as const)
			for (let c = from; c <= to; c++) sample.push(String.fromCodePoint(c));
		const ties: string[] = [];
		for (let i = 0; i < sample.length; i++)
			for (let j = i + 1; j < sample.length; j++)
				if (compareText(sample[i]!, sample[j]!) === 0)
					ties.push(`${show(sample[i]!)} = ${show(sample[j]!)}`);
		// Case pairs (upper and lower of one letter) are equal by design.
		expect(ties.filter((t) => t.split(' = ').every((x) => x.length > 0)).length).toBe(ties.length);
		expect(ties.filter((t) => !isCasePair(t))).toEqual([]);
	});
});

function isCasePair(tie: string): boolean {
	const [a, b] = tie.split(' = ').map((x) => String.fromCodePoint(parseInt(x.slice(2), 16)));
	return a!.toLowerCase() === b!.toLowerCase() || a!.toUpperCase() === b!.toUpperCase();
}
