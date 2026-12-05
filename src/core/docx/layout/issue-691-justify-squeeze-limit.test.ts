import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { layoutDocumentModel, type TextMeasurer } from './index';
import { justifiedSqueezeBudgetPx } from './paragraph-layout';
import { ptToPx } from './units';

// Issue #691: Word 16 mode 15 decides whether to squeeze a justified line to keep an overflowing
// word by comparing TeX-style integer cubic badness floor(r^3 / 100000) of shrinking all N spaces
// (capacity N * round(space / 4) in 1/4096 pt) against expanding the remaining N - 1 spaces when
// the word wraps (capacity (N - 1) * round(space / 2)).

// Exact Calibri regular `hmtx` advances (2048 units per em) for the characters in the fixtures:
// `createEstimatedMeasurer()` rounds advances to 0.01/1000 em, which drifts ~0.003 pt across a
// 100-character line — larger than the 0.0004 pt step of the #691 sweep.
const CALIBRI_HMTX: Readonly<Record<string, number>> = {
	' ': 463,
	'.': 517,
	'0': 1038,
	'1': 1038,
	'2': 1038,
	'3': 1038,
	'4': 1038,
	'5': 1038,
	'6': 1038,
	'7': 1038,
	'8': 1038,
	'9': 1038,
	a: 981,
	b: 1076,
	c: 866,
	d: 1076,
	e: 1019,
	f: 625,
	g: 964,
	h: 1076,
	i: 470,
	j: 490,
	k: 931,
	l: 470,
	m: 1636,
	n: 1076,
	o: 1080,
	p: 1076,
	q: 1076,
	r: 714,
	s: 801,
	t: 686,
	u: 1076,
	v: 925,
	w: 1464,
	x: 887,
	y: 927,
	z: 809,
};

function createCalibriHmtxMeasurer(): TextMeasurer {
	const fallback = createEstimatedMeasurer();
	return {
		...fallback,
		widthOf(text, font) {
			if (font.family.toLowerCase() === 'calibri' && !font.bold && !font.italic) {
				let sum = 0;
				let allFound = true;
				for (const ch of text) {
					const adv = CALIBRI_HMTX[ch];
					if (adv === undefined) {
						allFound = false;
						break;
					}
					sum += adv;
				}
				if (allFound) return (sum / 2048) * font.sizePx;
			}
			return fallback.widthOf(text, font);
		},
	};
}

async function firstLines(name: string): Promise<string[]> {
	const { model } = await loadDocx(
		await readFile(new URL(`./fixtures/word-parity/issue-691-${name}.docx`, import.meta.url)),
	);
	const { pages } = layoutDocumentModel(model, createCalibriHmtxMeasurer());
	const seen = new Set<string>();
	const lines: string[] = [];
	for (const page of pages)
		for (const column of page.columns)
			for (const block of column.blocks) {
				if (block.kind !== 'paragraph' || seen.has(block.blockId)) continue;
				seen.add(block.blockId);
				const text = (block.lines[0]?.fragments ?? []).map((fragment) => fragment.text).join('');
				lines.push(text.replace(/\s+/g, ' ').trim());
			}
	return lines;
}

describe('justified squeeze cubic badness matches Word 16 (issue #691)', () => {
	it('wraps `de` in paragraph 001 (N=18, d=-0.0007 pt) and keeps `de` in paragraph 002 (N=30, d=+0.0030 pt)', async () => {
		const lines = (await firstLines('justified-squeeze-limit')).filter((l) => /^\d{3}\b/.test(l));
		expect(lines).toHaveLength(2);
		expect(lines[0]!.split(' ').at(-1)).not.toBe('de');
		expect(lines[1]!.split(' ').at(-1)).toBe('de');
	});

	it('matches Word on the control document', async () => {
		const lines = (await firstLines('justified-squeeze-limit-control')).filter((l) =>
			/^\d{3}\b/.test(l),
		);
		expect(lines.length).toBeGreaterThanOrEqual(2);
		expect(lines[0]!.split(' ').at(-1)).toBe('de');
		expect(lines[1]!.split(' ').at(-1)).not.toBe('de');
	});

	it('matches Word across all five groups of the 0.0004 pt sweep', async () => {
		const lines = await firstLines('justified-squeeze-limit-sweep');
		// Each group has a heading followed by numbered paragraphs (001..135).
		// From issue #691's measured Word 16 table:
		// Group 1 (001..026, N=12, de):    Word keeps 001..010 (10), wraps 011..026
		// Group 2 (027..052, N=18, de):    Word keeps 027..036 (10), wraps 037..052
		// Group 3 (053..078, N=18, ipsum): Word keeps 053..066 (14), wraps 067..078
		// Group 4 (079..104, N=24, de):    Word keeps 079..095 (17), wraps 096..104
		// Group 5 (105..135, N=30, de):    Word keeps 105..124 (20), wraps 125..135
		const groups: { word: string; kept: string[] }[] = [];
		for (const line of lines) {
			const match = /^(\d{3})\b/.exec(line);
			if (!match) {
				groups.push({ word: line.includes('ipsum') ? 'ipsum' : 'de', kept: [] });
			} else {
				const current = groups.at(-1);
				if (!current) continue;
				if (line.split(' ').at(-1) === current.word) current.kept.push(match[1]!);
			}
		}
		expect(groups.map((g) => g.kept.length)).toEqual([10, 10, 14, 17, 20]);
		expect(groups.map((g) => g.kept.at(-1))).toEqual(['010', '036', '066', '095', '124']);
	});

	it('reproduces Word 16 limits to 0.0003 pt for Calibri 11 pt and Arial 11 pt', () => {
		// Calibri 11 pt: space = 463/2048 * 11 pt, ` de` = 2558/2048 * 11 pt, ` ipsum` = 5522/2048 * 11 pt.
		const calibriSpPx = ptToPx((463 * 22) / 4096);
		const dePx = ptToPx((2558 * 22) / 4096);
		const ipsumPx = ptToPx((5522 * 22) / 4096);
		const toPt = (px: number) => (px * 72) / 96;

		expect(toPt(justifiedSqueezeBudgetPx(calibriSpPx * 12, 12, dePx))).toBeCloseTo(4.8501, 3);
		expect(toPt(justifiedSqueezeBudgetPx(calibriSpPx * 18, 18, dePx))).toBeCloseTo(4.7568, 3);
		expect(toPt(justifiedSqueezeBudgetPx(calibriSpPx * 18, 18, ipsumPx))).toBeCloseTo(10.2749, 3);
		expect(toPt(justifiedSqueezeBudgetPx(calibriSpPx * 24, 24, dePx))).toBeCloseTo(4.7158, 3);
		expect(toPt(justifiedSqueezeBudgetPx(calibriSpPx * 30, 30, dePx))).toBeCloseTo(4.6885, 3);

		// Arial 11 pt `a` at N = 40: space = 569/2048 * 11 pt, ` a` = 1708/2048 * 11 pt.
		// Word 16 rises past N = 28 to ~3.178 pt (+0.071 pt above the old linear rule 3.1076 pt).
		const arialSpPx = ptToPx((569 * 22) / 4096);
		const arialAPx = ptToPx((1708 * 22) / 4096);
		expect(toPt(justifiedSqueezeBudgetPx(arialSpPx * 40, 40, arialAPx))).toBeCloseTo(3.178, 2);
	});
});
