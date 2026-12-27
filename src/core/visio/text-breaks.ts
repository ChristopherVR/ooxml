import { isEastAsianChar } from '../text/east-asian';
import {
	kinsokuSets,
	prohibitedAtLineEnd,
	prohibitedAtLineStart,
	type KinsokuLanguage,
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
const SPACES = ' \u2002\u2003';
const TOKENS = new RegExp(
	`\\r\\n?|[\\n\u2028]|\\t|[${SPACES}]+|[^\\r\\n\u2028\\t${SPACES}${BREAK_AFTER}]*[${BREAK_AFTER}]|[^\\r\\n\u2028\\t${SPACES}${BREAK_AFTER}]+`,
	'g',
);
const HANGUL = /\p{Script=Hangul}/u;
const lastOf = (text: string) => Array.from(text.slice(-2)).at(-1) ?? '';

/**
 * The kinsoku language of a run's `Char.LangID`: Visio 16 breaks between ideographs only in
 * Japanese and Chinese text. In any other language (Korean and the English default included) they
 * are letters of one word, cut only where it is wider than the line.
 */
function eastAsian(run: VisioTextRun): KinsokuLanguage | undefined {
	const primary = (run.language ?? 0) & 0x3ff;
	if (primary === 0x11) return 'ja';
	if (primary !== 0x04) return undefined;
	return run.language === 0x0804 || run.language === 0x1004 ? 'zh-Hans' : 'zh-Hant';
}

/** Whether an East Asian line may break between two characters. */
function breaksBetween(before: string, after: string, language: KinsokuLanguage): boolean {
	if (!isEastAsianChar(before) && !isEastAsianChar(after)) return false;
	if (HANGUL.test(before) || HANGUL.test(after)) return false;
	const sets = kinsokuSets(language);
	return !prohibitedAtLineEnd(before, sets) && !prohibitedAtLineStart(after, sets);
}

/** A word of an East Asian run, cut where its line may break. */
function eastAsianWords(text: string, language: KinsokuLanguage): string[] {
	const words: string[] = [];
	let word = '',
		last = '';
	for (const char of text) {
		if (word && breaksBetween(last, char, language)) {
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
	const ends = new RegExp(`[${BREAK_AFTER}]$`);
	let word: VisioTextRun[] = [],
		last = '';
	for (const run of runs) {
		const language = eastAsian(run);
		for (const token of run.text.match(TOKENS) ?? []) {
			const kind = kindOf(token);
			const parts = kind === 'word' && language ? eastAsianWords(token, language) : [token];
			for (const text of parts) {
				const joins =
					kind === 'word' &&
					!ends.test(last) &&
					!(
						language &&
						last &&
						breaksBetween(last, String.fromCodePoint(text.codePointAt(0)!), language)
					);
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
			}
		}
	}
	if (word.length) yield { kind: 'word', pieces: word };
}
