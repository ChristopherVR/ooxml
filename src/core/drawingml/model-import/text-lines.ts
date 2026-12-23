import { damaged, MODEL_IMPORT_LIMITS, tooLarge } from './source-model';

const MAX_NUMBER_LENGTH = 64;

/** The lines of a text format, without their ends (LF, CRLF or a lone CR). */
export function* textLines(text: string): Generator<string> {
	let start = 0;
	while (start <= text.length) {
		let end = start;
		for (; end < text.length; end++) {
			const code = text.charCodeAt(end);
			if (code === 10 || code === 13) break;
		}
		if (end - start > MODEL_IMPORT_LIMITS.lineLength) tooLarge('A line of the model is too long.');
		yield text.slice(start, end);
		start = end + (text.charCodeAt(end) === 13 && text.charCodeAt(end + 1) === 10 ? 2 : 1);
	}
}

/** The words of a line, split at spaces and tabs. */
export function lineWords(line: string): string[] {
	const words: string[] = [];
	let start = -1;
	for (let i = 0; i <= line.length; i++) {
		const space = i === line.length || line.charCodeAt(i) <= 32;
		if (space && start >= 0) {
			words.push(line.slice(start, i));
			start = -1;
		} else if (!space && start < 0) start = i;
	}
	return words;
}

/** A decimal number; anything else (NaN, infinity, hexadecimal, nothing) is a damaged file. */
export function finiteNumber(word: string | undefined): number {
	if (!word || word.length > MAX_NUMBER_LENGTH) return damaged('A number is missing or too long.');
	for (let i = 0; i < word.length; i++) {
		const code = word.charCodeAt(i);
		const digit = code >= 48 && code <= 57;
		// + - . E e
		if (!digit && code !== 43 && code !== 45 && code !== 46 && code !== 69 && code !== 101)
			return damaged('The model holds a value that is not a number.');
	}
	const value = Number(word);
	return Number.isFinite(value) ? value : damaged('The model holds a number that is not finite.');
}

export function wholeNumber(word: string | undefined): number {
	const value = finiteNumber(word);
	return Number.isSafeInteger(value) ? value : damaged('An index is not a whole number.');
}
