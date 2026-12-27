import { isEastAsianChar } from '../text/east-asian';
import {
	kinsokuSets,
	prohibitedAtLineEnd,
	prohibitedAtLineStart,
	type KinsokuSets,
} from '../text/kinsoku';
import type { VisioTextRun } from './model';

/** One piece of a line: a word, the spaces after it, one tab character or a line separator. */
export interface VisioTextUnit {
	kind: 'word' | 'space' | 'tab' | 'break';
	pieces: VisioTextRun[];
}

/** A soft hyphen: nothing, unless its line ends there. */
export const SOFT_HYPHEN = '\u00ad';
/**
 * What Visio 16 breaks a line after besides a space: hyphen, slash, backslash, en and em dash and
 * soft hyphen. No other punctuation, not U+2010 and not the zero-width space.
 */
const BREAK_AFTER = `\\-/\\\\\u2013\u2014${SOFT_HYPHEN}`;
/** The spaces that end a word and hang past the edge. A no-break, thin or ideographic one does not. */
export const VISIO_LINE_SPACES = ' \u2002\u2003';
const SPACES = VISIO_LINE_SPACES;
const ENDS = new RegExp(`[${BREAK_AFTER}]$`);
/** Thai text does not break after a slash or a backslash. */
const THAI_ENDS = /[-\u2013\u2014\u00ad]$/;
const TOKENS = new RegExp(
	`\\r\\n?|[\\n\u2028]|\\t|[${SPACES}]+|[^\\r\\n\u2028\\t${SPACES}${BREAK_AFTER}]*[${BREAK_AFTER}]|[^\\r\\n\u2028\\t${SPACES}${BREAK_AFTER}]+`,
	'g',
);
const HANGUL = /\p{Script=Hangul}/u;
const lastOf = (text: string) => Array.from(text.slice(-2)).at(-1) ?? '';

const THAI_LANGUAGE = 1054;
const THAI = /[\u0e00-\u0e7f]+/g;
const LETTER = /[\p{L}\p{N}]/u;
let thaiWords: Intl.Segmenter | undefined;

/**
 * Where Thai text breaks between its words, as offsets into the text of all runs: Visio 16 does so
 * in text whose language is Thai, and anywhere else cuts it as one long word. The words come from
 * the platform's dictionary, which splits some compounds that Visio's keeps. Without
 * `Intl.Segmenter` there are no breaks.
 */
function thaiBreaks(runs: readonly VisioTextRun[]): ReadonlySet<number> {
	const breaks = new Set<number>();
	if (typeof Intl.Segmenter !== 'function' || !runs.some((run) => run.language === THAI_LANGUAGE))
		return breaks;
	thaiWords ??= new Intl.Segmenter('th', { granularity: 'word' });
	const text = runs.map((run) => run.text).join('');
	for (const { 0: run, index } of text.matchAll(THAI)) {
		for (const word of thaiWords.segment(run)) if (word.index) breaks.add(index + word.index);
		// Letters and digits of another script next to it are words of their own.
		if (LETTER.test(text[index - 1] ?? '')) breaks.add(index);
		if (LETTER.test(text[index + run.length] ?? '')) breaks.add(index + run.length);
	}
	return breaks;
}

const JAPANESE = kinsokuSets('ja');
/**
 * Visio 16's own sets for Chinese, simplified and traditional alike, which are not Word's: a
 * percent sign may start a line, a full-width dollar sign may end one and a full-width tilde may
 * not start one. Its Japanese ones are Word's (`scripts/office/visio/record-visio-text-lines.ps1`, each
 * character at the start and at the end of a line).
 */
const CHINESE: KinsokuSets = {
	noStart:
		'!),.:;?]}\u00a8\u00b7\u2015\u2016\u2019\u201d\u2026\u3001\u3002\u3003\u3005\u3009\u300b\u300d\u300f\u3011\u3015\u3017\uff01\uff02\uff07\uff09\uff0c\uff0e\uff1a\uff1b\uff1f\uff3d\uff40\uff5c\uff5d\uff5e\uffe0',
	noEnd:
		'([{\u00b7\u2018\u201c\u3008\u300a\u300c\u300e\u3010\u3014\u3016\uff08\uff0e\uff3b\uff5b\uffe1\uffe5',
};

/**
 * The line rules for a run's `Char.LangID`: Visio 16 breaks between ideographs only in Japanese and
 * Chinese text. In any other language (Korean and the English default included) they are letters
 * of one word, cut only where it is wider than the line.
 */
function eastAsian(run: VisioTextRun): KinsokuSets | undefined {
	const primary = (run.language ?? 0) & 0x3ff;
	return primary === 0x11 ? JAPANESE : primary === 0x04 ? CHINESE : undefined;
}

/** Whether an East Asian line may break between two characters. */
function breaksBetween(before: string, after: string, sets: KinsokuSets): boolean {
	if (!isEastAsianChar(before) && !isEastAsianChar(after)) return false;
	if (HANGUL.test(before) || HANGUL.test(after)) return false;
	return !prohibitedAtLineEnd(before, sets) && !prohibitedAtLineStart(after, sets);
}

/** A word that starts at `offset`, cut at the Thai breaks inside it. */
function thaiPieces(word: string, offset: number, breaks: ReadonlySet<number>): string[] {
	const pieces: string[] = [];
	let from = 0;
	for (let at = 1; at < word.length; at++)
		if (breaks.has(offset + at)) {
			pieces.push(word.slice(from, at));
			from = at;
		}
	pieces.push(word.slice(from));
	return pieces;
}

/** A word of an East Asian run, cut where its line may break. */
function eastAsianWords(text: string, sets: KinsokuSets): string[] {
	const words: string[] = [];
	let word = '',
		last = '';
	for (const char of text) {
		if (word && breaksBetween(last, char, sets)) {
			words.push(word);
			word = '';
		}
		word += char;
		last = char;
	}
	words.push(word);
	return words;
}

const kindOf = (token: string): VisioTextUnit['kind'] =>
	token === '\t'
		? 'tab'
		: token === '\u2028' || token === '\n' || token.startsWith('\r')
			? 'break'
			: SPACES.includes(token[0]!)
				? 'space'
				: 'word';

/**
 * Text as the pieces Visio 16 breaks lines between, in order. A word goes on through a change of
 * format (`scripts/office/visio/record-visio-text-lines.ps1`).
 */
export function* visioTextUnits(runs: readonly VisioTextRun[]): Generator<VisioTextUnit> {
	const thai = thaiBreaks(runs);
	let word: VisioTextRun[] = [],
		last = '',
		offset = 0;
	for (const run of runs) {
		const sets = eastAsian(run);
		const isThai = run.language === THAI_LANGUAGE;
		const ends = isThai ? THAI_ENDS : ENDS;
		for (const token of run.text.match(TOKENS) ?? []) {
			const kind = kindOf(token);
			const parts =
				kind !== 'word'
					? [token]
					: sets
						? eastAsianWords(token, sets)
						: isThai
							? thaiPieces(token, offset, thai)
							: [token];
			for (const text of parts) {
				const joins =
					kind === 'word' &&
					!ends.test(last) &&
					!(isThai && thai.has(offset)) &&
					!(sets && last && breaksBetween(last, String.fromCodePoint(text.codePointAt(0)!), sets));
				if (word.length && !joins) {
					yield { kind: 'word', pieces: word };
					word = [];
				}
				const piece = { ...run, text };
				if (kind === 'word') {
					word.push(piece);
					last = lastOf(text);
				} else {
					yield { kind, pieces: [piece] };
					last = '';
				}
				offset += text.length;
			}
		}
	}
	if (word.length) yield { kind: 'word', pieces: word };
}
