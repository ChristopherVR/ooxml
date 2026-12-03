// Which texts Excel treats as equal for `=`, COUNTIF and XMATCH (recorded with
// scripts/office/xlsx/record-xlsx-text-equality.ps1), against the key the engine hashes them by.
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { textKey } from './text-compare';

interface Pair {
	a: string;
	b: string;
	equal: boolean;
	countif: number;
	xmatch: number;
}
const { pairs } = JSON.parse(
	readFileSync(
		fileURLToPath(new URL('../__fixtures__/excel-text-equality.json', import.meta.url)),
		'utf8',
	),
) as { pairs: Pair[] };

describe('text equality as Excel finds it', () => {
	for (const p of pairs)
		it(`U+${[...p.a].map((c) => c.codePointAt(0)!.toString(16)).join('+')} vs U+${[...p.b].map((c) => c.codePointAt(0)!.toString(16)).join('+')}`, () => {
			expect(textKey(p.a) === textKey(p.b)).toBe(p.equal);
			expect(p.countif === 1).toBe(p.equal);
			expect(p.xmatch === 1).toBe(p.equal);
		});
});
