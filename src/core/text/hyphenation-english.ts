import type { HyphenationDictionary } from './hyphenation';
import { ENGLISH_PATTERNS } from './hyphenation-english-patterns';

const patterns = new Map<string, number[]>();
let longest = 0;
for (const pattern of ENGLISH_PATTERNS.trim().split(/\s+/u)) {
	const letters = pattern.replace(/\d/gu, '');
	patterns.set(letters, pattern.split(/[^\d]/u).map(Number));
	longest = Math.max(longest, letters.length);
}

/** Resolve overlapping Liang patterns. Odd weights mark allowed breaks and even weights forbid them. */
export const americanEnglishHyphenation: HyphenationDictionary = (word, leftMin, rightMin) => {
	if (!/^[a-z]+$/u.test(word)) return undefined;
	const padded = `.${word}.`;
	const weights = new Uint8Array(padded.length + 1);
	for (let start = 0; start < padded.length; start++) {
		const limit = Math.min(start + longest, padded.length);
		for (let end = start + 1; end <= limit; end++) {
			const pattern = patterns.get(padded.slice(start, end));
			if (pattern) {
				for (const [offset, weight] of pattern.entries())
					weights[start + offset] = Math.max(weights[start + offset] ?? 0, weight);
			}
		}
	}
	const points = [];
	for (let index = leftMin; index <= word.length - rightMin; index++) {
		if ((weights[index + 1] ?? 0) % 2 === 1) points.push(index);
	}
	return points;
};
