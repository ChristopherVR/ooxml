import { describe, expect, it } from 'vitest';
import type { LayoutFragment } from './result';
import { compressTagLine } from './tag-line-compress';

/** Fragments laid end to end from x = 0, as the layout gives them before compression. */
function line(...parts: (string | number)[]): LayoutFragment[] {
	let x = 0;
	return parts.map((part, runIndex) => {
		const tag = typeof part === 'number';
		const widthPx = tag ? part : part === ' ' ? 4 : part.length * 8;
		const fragment: LayoutFragment = {
			text: tag ? '' : part,
			xPx: x,
			widthPx,
			runIndex,
			...(tag && { contentControlTag: 'start' as const }),
		};
		x += widthPx;
		return fragment;
	});
}

// Word 16 sweeps (#415): the cut does not depend on a glyph's width or run, each space first gives
// up a quarter of its width, and the rows left over go one a glyph from the line's end backwards.
describe('compressTagLine', () => {
	it('leaves a line that fits alone', () => {
		const fragments = line('ab', ' ', 'cd');
		expect(compressTagLine(fragments, 40)).toBe(fragments);
	});

	it('takes a quarter of each space first, then whole rows from every glyph', () => {
		// 'i', 'mm', a tag, ' ', 'cd' and a hanging ' ': the text ends at 74.
		const fragments = line('i', 'mm', 30, ' ', 'cd', ' ');
		// Over by the space's quarter (1 px) and 9 rows: 1 row for each of the 6 glyphs, 3 left over.
		const width = 74 - 1 - 9 * 0.16;
		const out = compressTagLine(fragments, width);
		const cut = (index: number) => fragments[index]!.widthPx - out[index]!.widthPx;
		expect(cut(0)).toBeCloseTo(0.16);
		expect(cut(1)).toBeCloseTo(0.32);
		expect(cut(2)).toBe(0);
		// The space: its quarter, its row and one row of the remainder.
		expect(cut(3)).toBeCloseTo(1 + 0.32);
		expect(cut(4)).toBeCloseTo(0.64);
		// The hanging space keeps its width, and the line ends at the margin.
		expect(cut(5)).toBe(0);
		expect(out[4]!.xPx + out[4]!.widthPx).toBeCloseTo(width);
		// Per-glyph cut metadata records level and backward remainder tail for PDF export (#415).
		expect(out[0]!.tagCut).toEqual({ level: 1, tail: 0 });
		expect(out[1]!.tagCut).toEqual({ level: 1, tail: 0 });
		expect(out[2]!.tagCut).toBeUndefined();
		expect(out[3]!.tagCut).toEqual({ level: 1, tail: 1 });
		expect(out[4]!.tagCut).toEqual({ level: 1, tail: 2 });
		expect(out[5]!.tagCut).toBeUndefined();
	});

	it('records a partial backward-remainder tail when the remainder stops inside a word', () => {
		const fragments = line('abcd', 30, 'efgh');
		// Excess = 10 rows over 8 glyphs: level = 1, remainder = 2 (last 2 glyphs of 'efgh').
		const width = 94 - 10 * 0.16;
		const out = compressTagLine(fragments, width);
		expect(out[0]!.tagCut).toEqual({ level: 1, tail: 0 });
		expect(out[2]!.tagCut).toEqual({ level: 1, tail: 2 });
		expect(out[2]!.xPx + out[2]!.widthPx).toBeCloseTo(width);
	});

	it('squeezes only the spaces when their quarter covers the excess', () => {
		const fragments = line('ab', 30, ' ', 'cd', ' ', 'ef');
		const out = compressTagLine(fragments, 85);
		expect(out[2]!.widthPx).toBeCloseTo(3.5);
		expect(out[4]!.widthPx).toBeCloseTo(3.5);
		expect(out[3]!.widthPx).toBe(16);
		expect(out[5]!.xPx + out[5]!.widthPx).toBeCloseTo(85);
	});
});
