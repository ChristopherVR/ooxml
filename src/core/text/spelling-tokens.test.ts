import { expect, it } from 'vitest';
import { replaceWordAt, spellingTokens } from './spelling-tokens';

it('tokenises words and skips links, acronyms and one-letter words', () => {
	expect(spellingTokens("It's a tset of NASA café")).toEqual([
		{ word: "It's", start: 0 },
		{ word: 'tset', start: 7 },
		{ word: 'of', start: 12 },
		{ word: 'café', start: 20 },
	]);
	expect(spellingTokens('https://example.com/abc')).toEqual([]);
	expect(spellingTokens('a@b.com')).toEqual([]);
	// Only the address is skipped, not the prose around it.
	expect(spellingTokens('mail a@b.com tset')).toEqual([
		{ word: 'mail', start: 0 },
		{ word: 'tset', start: 13 },
	]);
});

it('replaces one word at an offset without treating $ patterns specially', () => {
	expect(replaceWordAt('a tset b', 2, 'tset', 'test')).toBe('a test b');
	expect(replaceWordAt('a tset b', 2, 'tset', '$&')).toBe('a $& b');
});

it('trims trailing apostrophes in linear time', () => {
	expect(spellingTokens("dogs' rock’’").map((t) => t.word)).toEqual(['dogs', 'rock']);
	const started = performance.now();
	spellingTokens(`a${"'".repeat(100_000)}x`);
	expect(performance.now() - started).toBeLessThan(1000);
});
