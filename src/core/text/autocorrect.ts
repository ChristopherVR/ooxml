import { diffText } from './text-diff';

export interface TextReplacementOptions {
	commonTypos: boolean;
	symbols: boolean;
}

export const AUTO_CORRECT_SYMBOLS: Readonly<Record<string, string>> = {
	'(c)': '\u00A9',
	'(C)': '\u00A9',
	'(r)': '\u00AE',
	'(R)': '\u00AE',
	'(tm)': '\u2122',
	'(TM)': '\u2122',
	'-->': '\u2192',
	'<--': '\u2190',
	'<->': '\u2194',
	'==>': '\u21D2',
	'<==': '\u21D0',
};

const COMMON_TYPOS: Readonly<Record<string, string>> = {
	adn: 'and',
	becuase: 'because',
	hte: 'the',
	occured: 'occurred',
	recieve: 'receive',
	seperate: 'separate',
	taht: 'that',
	teh: 'the',
	untill: 'until',
	waht: 'what',
	wiht: 'with',
};

function matchCase(source: string, replacement: string): string {
	if (source === source.toUpperCase() && source !== source.toLowerCase())
		return replacement.toUpperCase();
	const first = source.charAt(0);
	if (first === first.toUpperCase() && first !== first.toLowerCase())
		return replacement.charAt(0).toUpperCase() + replacement.slice(1);
	return replacement;
}

/** Correct a whole English word, keeping the case of the original. */
export function correctCommonTypo(word: string): string {
	const key = word.toLowerCase();
	const replacement = Object.hasOwn(COMMON_TYPOS, key) ? COMMON_TYPOS[key] : undefined;
	return replacement === undefined ? word : matchCase(word, replacement);
}

/** Correct whole tokens changed in a text draft. Existing words and punctuation are preserved. */
export function correctEditedText(
	text: string,
	previous: string,
	options: TextReplacementOptions,
	/** Offsets into `text`, such as a selection's, that are moved to the same place in the result. */
	offsets: number[] = [],
): string {
	if (text === previous || (!options.commonTypos && !options.symbols)) return text;

	const changes = diffText(previous, text);
	let index = 0;
	let change = changes[index];
	const typed = [...offsets];
	let shift = 0;
	return text.replace(/\S+/g, (token: string, start: number) => {
		const result = correct(token, start);
		const from = start + shift;
		shift += result.length - token.length;
		typed.forEach((offset, index) => {
			if (offset >= start + token.length) offsets[index] = offset + shift;
			else if (offset > start && result !== token)
				offsets[index] = from + Math.min(offset - start, result.length);
		});
		return result;
	});
	function correct(token: string, start: number): string {
		const end = start + token.length;
		while (change && change.toEnd <= start) change = changes[++index];
		if (!change || change.toStart >= end) return token;

		if (options.symbols) {
			const [, shortcut, punctuation = ''] =
				/^(\([a-z]+\)|[<=>-]+|\.{3})([.,!?;:]*)$/i.exec(token) ?? [];
			if (shortcut === '...') return '…' + punctuation;
			if (shortcut && Object.hasOwn(AUTO_CORRECT_SYMBOLS, shortcut)) {
				const replacement = AUTO_CORRECT_SYMBOLS[shortcut];
				if (replacement) return replacement + punctuation;
			}
		}
		return options.commonTypos ? token.replace(/^[a-z]+(?=[.,!?;:]*$)/i, correctCommonTypo) : token;
	}
}
