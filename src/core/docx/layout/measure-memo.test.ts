import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import { createLayoutSession } from './layout-session';
import { createFakeMeasurer, type LayoutFontSpec, type TextMeasurer } from './measure';
import { isMemoizedMeasurer, memoizedMeasurer, memoizedPair } from './measure-memo';
import { pairKerningPx } from './paragraph-tokens';
import type { LayoutDocumentInput } from './input';

/** A measurer whose answers depend on every field of the spec, counting its calls. */
function strictMeasurer() {
	const calls = { width: 0, height: 0, ascent: 0 };
	const fieldsOf = (font: LayoutFontSpec) => JSON.stringify(font, Object.keys(font).sort());
	const measurer: TextMeasurer = {
		widthOf(text, font) {
			calls.width++;
			return text.length * font.sizePx + (fieldsOf(font).length % 7) / 10;
		},
		lineHeightOf(font) {
			calls.height++;
			return font.sizePx * 1.2 + (fieldsOf(font).length % 5) / 10;
		},
		ascentOf(font) {
			calls.ascent++;
			return font.sizePx + (fieldsOf(font).length % 3) / 10;
		},
	};
	return { measurer, calls };
}

const base: LayoutFontSpec = { family: 'Calibri', sizePx: 14 };

describe('memoizedMeasurer', () => {
	it('measures each text once per face and keeps every spec field apart', () => {
		const { measurer, calls } = strictMeasurer();
		const memo = memoizedMeasurer(measurer);
		const variants: LayoutFontSpec[] = [
			base,
			{ ...base, family: 'Arial' },
			{ ...base, authoredFamily: 'Theme' },
			{ ...base, fallback: { alternate: 'Arial' } },
			{ ...base, fallback: { panose: '020F0502020204030204' } },
			{ ...base, fallback: { generic: 'serif' } },
			{ ...base, sizePx: 15 },
			{ ...base, bold: true },
			{ ...base, bold: false },
			{ ...base, italic: true },
			{ ...base, kerning: 'normal' },
			{ ...base, kerning: 'none' },
			{ ...base, ligatures: 'standard' },
			{ ...base, smallCaps: true },
		];
		for (let pass = 0; pass < 3; pass++)
			for (const font of variants) {
				// A fresh but equal spec object shares the face of the first.
				const copy = { ...font };
				expect(memo.widthOf('word', copy)).toBe(measurer.widthOf('word', font));
				expect(memo.lineHeightOf(copy)).toBe(measurer.lineHeightOf(font));
				expect(memo.ascentOf!(copy)).toBe(measurer.ascentOf!(font));
			}
		// One measurement per face for the memo, plus one per check above.
		expect(calls.width).toBe(variants.length + variants.length * 3);
		expect(calls.height).toBe(variants.length + variants.length * 3);
		expect(calls.ascent).toBe(variants.length + variants.length * 3);
	});

	it('shares its memory with a wrapper around it and remembers kerning pairs', () => {
		const { measurer, calls } = strictMeasurer();
		const memo = memoizedMeasurer(measurer);
		const nested = memoizedMeasurer(memo);
		expect(isMemoizedMeasurer(memo) && isMemoizedMeasurer(nested)).toBe(true);
		expect(isMemoizedMeasurer(measurer)).toBe(false);
		memo.widthOf('a', base);
		nested.widthOf('a', base);
		expect(calls.width).toBe(1);
		const kerning = { ...base, kerning: 'normal' as const };
		const expected =
			measurer.widthOf('AV', kerning) -
			measurer.widthOf('A', kerning) -
			measurer.widthOf('V', kerning);
		calls.width = 0;
		expect(pairKerningPx(nested, kerning, 'A', 'V')).toBe(expected);
		expect(pairKerningPx(memo, { ...kerning }, 'A', 'V')).toBe(expected);
		expect(calls.width).toBe(3);
		// Without a memo the pair is measured every time.
		expect(memoizedPair(measurer, kerning, 'A', 'V', () => 7)).toBe(7);
	});

	it('lays a document out as the raw measurer does, measuring each width once', () => {
		const text = 'Kerning pairs AV To Wa and repeated words words words. '.repeat(30);
		const input: LayoutDocumentInput = {
			sections: [
				{
					page: {
						widthPx: 400,
						heightPx: 300,
						marginTopPx: 20,
						marginRightPx: 20,
						marginBottomPx: 20,
						marginLeftPx: 20,
					},
					blocks: [0, 1, 2].map((i) => ({
						kind: 'paragraph' as const,
						id: String(i),
						runs: [
							{ text, kerningThresholdPt: 1 },
							{ text: ' bold ', bold: true },
							{ text: `${text} tail ${i}` },
						],
					})),
				},
			],
		};
		const keys = new Set<string>();
		let calls = 0;
		const fake = createFakeMeasurer();
		const counting: TextMeasurer = {
			widthOf(value, font) {
				calls++;
				keys.add(`${JSON.stringify(font)}|${value}`);
				return fake.widthOf(value, font);
			},
			lineHeightOf: (font) => fake.lineHeightOf(font),
		};
		const expected = layoutDocument(input, createFakeMeasurer());
		expect(layoutDocument(input, counting)).toEqual(expected);
		expect(calls).toBe(keys.size);
		calls = 0;
		const session = createLayoutSession(counting);
		expect(session.layoutDocument(input)).toEqual(expected);
		const first = calls;
		expect(session.layoutDocument(structuredClone(input))).toEqual(expected);
		// The session already knows every width.
		expect(calls).toBe(first);
	});
});
