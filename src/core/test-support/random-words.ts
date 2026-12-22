/** Random sentences and edits of them, for merges that must not make up words. */

const WORDS = ['16', '17', '120', '1,250', '5%', 'and', 'Bob', 'Ann', 'an', 'the', 'then', "don't"];

export interface RandomTexts {
	below: (count: number) => number;
	sentence: (words: number) => string;
	/** One to three edits: by letters inside words, or by whole words. */
	change: (text: string) => string;
}

export function randomTexts(seed: number): RandomTexts {
	let state = seed;
	const below = (count: number): number => {
		state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
		return (state >> 8) % count;
	};
	const word = (): string => WORDS[below(WORDS.length)]!;
	const sentence = (words: number): string => Array.from({ length: words }, word).join(' ');
	const change = (text: string): string => {
		let next = text;
		for (let times = 1 + below(3); times > 0; times--) {
			const kind = below(3);
			if (kind === 0) {
				const at = below(next.length + 1);
				const added = ['1', '6', 'a', 'n', ' ', ', ', '.'][below(7)]!;
				next = next.slice(0, at) + added + next.slice(at + below(3));
			} else {
				const words = next.split(' ');
				const added = kind === 1 ? [word()] : [word(), word()];
				words.splice(below(words.length + 1), below(3), ...added.slice(below(2)));
				next = words.join(' ');
			}
		}
		return next;
	};
	return { below, sentence, change };
}

/** Words split at white space, several marks in a row and after a percent sign, without the punctuation around them. */
const plainWords = (text: string): string[] =>
	text
		.replace(/(\d%|%)/gu, (sign) => (sign === '%' ? ' ' : `${sign} `))
		.split(/\s+|[.,']{2,}/u)
		.map((item) => item.replace(/^[.,']+|[.,']+$/gu, ''));

/** The words of `text` that none of `versions` has. */
export function inventedWords(text: string, versions: readonly string[]): string[] {
	const known = new Set(versions.flatMap(plainWords));
	return plainWords(text).filter((item) => item !== '' && !known.has(item));
}
