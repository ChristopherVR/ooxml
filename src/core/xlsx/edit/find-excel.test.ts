// Find's matching against Range.Find recorded from native Excel (whole cell or part, with and
// without match case, wildcards): text is matched character by character with simple case folding,
// never by accent, width, ligature or hyphen, unlike how text sorts.
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { queryPattern } from './find';

interface Recorded {
	haystack: string[];
	finds: { query: string; wholeCell: boolean; matchCase: boolean; hits: number[] }[];
}

const recorded = JSON.parse(
	readFileSync(fileURLToPath(new URL('../__fixtures__/excel-find.json', import.meta.url)), 'utf8'),
) as Recorded;

const show = (text: string): string =>
	[...text].map((c) => (c >= ' ' && c <= '~' ? c : `U+${c.codePointAt(0)!.toString(16)}`)).join('');

describe('Find matches as Excel does', () => {
	for (const find of recorded.finds) {
		const name = `${show(find.query)} ${find.wholeCell ? 'whole' : 'part'}${find.matchCase ? ' match case' : ''}`;
		it(name, () => {
			const pattern = queryPattern({
				text: find.query,
				wholeCell: find.wholeCell,
				matchCase: find.matchCase,
			} as Parameters<typeof queryPattern>[0]);
			const hits = recorded.haystack
				.map((text, i) => (pattern?.test(text) ? i : -1))
				.filter((i) => i >= 0);
			expect(hits.map((i) => show(recorded.haystack[i]!))).toEqual(
				[...find.hits].sort((a, b) => a - b).map((i) => show(recorded.haystack[i]!)),
			);
		});
	}
});
