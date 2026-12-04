import { describe, expect, it } from 'vitest';
import { compareText } from './text-compare';
import { compareTextByKey, textSortKey } from './text-sort-key';

/** A seeded generator of numbers in [0, 1). */
function random(seed: number): () => number {
	let s = seed >>> 0;
	return () => {
		s = (s + 0x6d2b79f5) >>> 0;
		let t = s;
		t = Math.imul(t ^ (t >>> 15), t | 1);
		t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
		return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
	};
}

describe('textSortKey', () => {
	it('leaves out ignorable characters and has no key for text outside ASCII', () => {
		expect(textSortKey('co-op')).toBe(textSortKey('coop'));
		expect(textSortKey('ABC')).toBe(textSortKey('abc'));
		expect(textSortKey('café')).toBeUndefined();
		expect(textSortKey('')).toBe('');
		expect(textSortKey('x'.repeat(10_000))).toHaveLength(10_000);
	});

	it('orders seeded texts exactly as compareText does', () => {
		// Letters of both cases, digits, spaces, hyphens, apostrophes, symbols and a few accents,
		// with shared beginnings so ties beyond the primary level occur.
		const alphabet = "aAbBzZ09 -'_.,!#~^`$€é";
		const next = random(20261204);
		const word = () =>
			Array.from(
				{ length: 1 + Math.floor(next() * 6) },
				() => alphabet[Math.floor(next() * alphabet.length)],
			).join('');
		const texts = Array.from({ length: 400 }, () => (next() < 0.5 ? 'shared ' : '') + word());
		const keys = texts.map(textSortKey);
		for (const caseSensitive of [false, true])
			for (let i = 0; i < texts.length; i++)
				for (let j = 0; j < texts.length; j += 7) {
					const a = texts[i]!;
					const b = texts[j]!;
					expect(Math.sign(compareTextByKey(a, keys[i], b, keys[j], caseSensitive))).toBe(
						Math.sign(compareText(a, b, caseSensitive)),
					);
				}
	});
});
