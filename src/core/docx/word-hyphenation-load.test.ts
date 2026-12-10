// A French pattern set that fails to load must not take English hyphenation down with it.
import { describe, expect, it, vi } from 'vitest';
import { loadWordHyphenation } from './word-hyphenation';

vi.mock('../text/hyphenation-french', () => {
	throw new Error('the French patterns are unavailable');
});

const model = (mode: number) => ({
	autoHyphenation: true,
	compatibilityMode: mode,
});

describe('loadWordHyphenation when the French patterns fail to load', () => {
	it('still hyphenates English in a modern document and leaves French unhyphenated', async () => {
		const dictionary = await loadWordHyphenation(model(15) as never);
		expect(dictionary).toBeDefined();
		expect(dictionary!('formatting', 2, 3, 'en-US')).toEqual([3, 6]);
		expect(dictionary!('établissement', 2, 3, 'fr-FR')).toEqual([]);
	});

	it('gives a legacy document no dictionary, so English keeps its syllable rules', async () => {
		expect(await loadWordHyphenation(model(14) as never)).toBeUndefined();
	});
});
