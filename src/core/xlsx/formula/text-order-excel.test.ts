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
	lists: Record<string, { items: string[]; less: string[] }>;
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
		const { items, less } = recorded.lists[name]!;
		it('order every pair as Excel does', () => {
			const wrong: string[] = [];
			for (let i = 0; i < items.length; i++)
				for (let j = i + 1; j < items.length; j++) {
					const excel = less[i]![j] === '1' ? -1 : less[j]![i] === '1' ? 1 : 0;
					const mine = Math.sign(compareText(items[i]!, items[j]!));
					if (excel !== mine)
						wrong.push(`${show(items[i]!)} vs ${show(items[j]!)}: ${excel} not ${mine}`);
				}
			expect(wrong).toEqual([]);
		});
	});
});
