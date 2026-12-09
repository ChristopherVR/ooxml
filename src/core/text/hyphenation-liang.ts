import type { HyphenationDictionary } from './hyphenation';

/**
 * A hyphenation dictionary from Liang patterns (whitespace-separated, as in TeX and LibreOffice
 * pattern files): digits between letters weigh a break there, odd weights allow it and even
 * weights forbid it, and `.` anchors a pattern to a word edge. `letters` decides which words the
 * patterns cover; any other word returns `undefined`. DOM-free.
 */
export function liangDictionary(source: string, letters: RegExp): HyphenationDictionary {
	const patterns = new Map<string, number[]>();
	let longest = 0;
	for (const pattern of source.trim().split(/\s+/u)) {
		const key = pattern.replace(/\d/gu, '');
		patterns.set(key, pattern.split(/[^\d]/u).map(Number));
		longest = Math.max(longest, key.length);
	}
	return (word, leftMin, rightMin) => {
		if (!letters.test(word)) return undefined;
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
}
