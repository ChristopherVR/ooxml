// Find (Word's Find and Replace dialog) as a matcher over the document's text. The text holds a
// paragraph mark as `\r` and every break or object as the codes in find-syntax.ts; this module
// only matches strings, so the UI maps each match back to document positions.
import type { FindFormatCriteria } from './find-format-criteria';
import {
	escapeFindChar,
	findCodeSource,
	FindPatternError,
	normalizeFindTabCode,
} from './find-syntax';
import { wildcardSource } from './find-wildcards';

/** The Find options of the dialog's More >> section. */
export interface FindOptions {
	readonly matchCase?: boolean;
	readonly wholeWords?: boolean;
	readonly wildcards?: boolean;
	readonly matchPrefix?: boolean;
	readonly matchSuffix?: boolean;
	readonly ignorePunctuation?: boolean;
	readonly ignoreWhitespace?: boolean;
	/** Optional formatting criteria (Word's Format > Font, Paragraph, Style). */
	readonly format?: FindFormatCriteria;
}

export interface FindMatch {
	readonly start: number;
	readonly end: number;
	readonly text: string;
	/** `groups[n]` is what the pattern's group n matched (`\n` in the replacement); `groups[0]` is the match. */
	readonly groups: readonly string[];
}

export interface FindPattern {
	readonly expression: RegExp;
	readonly groupCount: number;
}

const WORD_CHARACTERS = '\\p{L}\\p{M}\\p{N}_';
/** Text white space a literal search may skip, but not a paragraph mark, line or page break. */
const WHITE_SPACE_SKIP = '[^\\S\\r\\v\\f]';
const PUNCTUATION_SKIP = '\\p{P}';
/** A soft hyphen shows only where a line breaks, so a search skips over one inside a match. */
const SOFT_HYPHEN_SKIP = '\\u00AD';
const SOFT_HYPHEN = '­';

const WORD_WHITE_SPACE = '[ \\t\\u00a0]';

interface Atom {
	readonly source: string;
	/** The character a plain (not coded) atom searches for. */
	readonly literal?: string;
	/** Whether the atom matches a fixed or variable portion of a Word white-space run. */
	readonly space?: 'fixed' | 'run';
}

/** The atoms of a plain search: literal characters and Find codes. */
function literalAtoms(query: string): Atom[] {
	const atoms: Atom[] = [];
	for (let index = 0; index < query.length;) {
		const char = String.fromCodePoint(query.codePointAt(index) ?? 0);
		index += char.length;
		if (char === '^') {
			const rawCode = String.fromCodePoint(query.codePointAt(index) ?? 0);
			if (!query.charAt(index)) throw new FindPatternError('The search code ^ ends the pattern');
			index += rawCode.length;
			const code = normalizeFindTabCode(rawCode, query.charAt(index));
			if (code === 'w') {
				atoms.push({ source: WORD_WHITE_SPACE, space: 'run' });
			} else {
				const source = findCodeSource(code);
				atoms.push(/^[st]$/i.test(code) ? { source, space: 'fixed' } : { source });
			}
		} else if (char === SOFT_HYPHEN) {
			// A typed soft hyphen is not searched for; Find for an optional hyphen uses ^-.
			continue;
		} else {
			const source = escapeFindChar(char);
			atoms.push(
				/^[ \t\u00a0]$/u.test(char)
					? { source, literal: char, space: 'fixed' }
					: { source, literal: char },
			);
		}
	}
	return atoms;
}

/** Whether a plain search leaves this atom out because the options ignore its character. */
function ignored(atom: Atom, options: FindOptions): boolean {
	const char = atom.literal;
	if (char === undefined) return false;
	if (options.ignoreWhitespace && /^[^\S\r\v\f]$/u.test(char)) return true;
	return Boolean(options.ignorePunctuation) && /^\p{P}$/u.test(char);
}

/** Match one maximal run, optionally constrained by literal spaces, tabs or nonbreaking spaces.
 * Between two ^w codes, consume up to the first eligible separator; choosing a later one cannot
 * make more space available for the remaining codes. This avoids retrying every way to split a run.
 */
function whiteSpaceRunSource(literals: readonly string[]): string {
	if (literals.slice(1, -1).some((part) => !part)) return '(?!)';
	const inner = literals
		.slice(1, -1)
		.map((part) => WORD_WHITE_SPACE + '(?:(?!' + part + ')' + WORD_WHITE_SPACE + ')*' + part);
	const prefix = literals[0] ?? '';
	const suffix = literals.at(-1) ?? '';
	return (
		'(?<!' +
		WORD_WHITE_SPACE +
		')' +
		prefix +
		inner.join('') +
		WORD_WHITE_SPACE +
		'+' +
		suffix +
		'(?!' +
		WORD_WHITE_SPACE +
		')'
	);
}

function plainAtomSources(atoms: readonly Atom[]): string[] {
	if (!atoms.some((atom) => atom.space === 'run')) return atoms.map((atom) => atom.source);
	const sources: string[] = [];
	let whitespace: Atom[] = [];
	const flush = () => {
		if (!whitespace.length) return;
		const runs = [''];
		for (const atom of whitespace) {
			if (atom.space === 'run') runs.push('');
			else runs[runs.length - 1] += atom.source;
		}
		if (runs.length > 1) sources.push(whiteSpaceRunSource(runs));
		else sources.push(...whitespace.map((atom) => atom.source));
		whitespace = [];
	};
	for (const atom of atoms) {
		if (atom.space) {
			whitespace.push(atom);
		} else {
			flush();
			sources.push(atom.source);
		}
	}
	flush();
	return sources;
}

/**
 * The expression for a query and its options, or `null` when the query can match nothing. A
 * wildcard query ignores the options Word disables with wildcards (whole words, prefix, suffix and
 * the ignore options).
 */
export function compileFindPattern(query: string, options: FindOptions = {}): FindPattern | null {
	if (!query) return null;
	const flags = options.matchCase ? 'gu' : 'giu';
	if (options.wildcards) {
		const { source, groupCount } = wildcardSource(query);
		return { expression: new RegExp(source, flags), groupCount };
	}
	const atoms = literalAtoms(query).filter((atom) => !ignored(atom, options));
	if (!atoms.length) return null;
	const skips = [SOFT_HYPHEN_SKIP];
	if (options.ignoreWhitespace) skips.push(WHITE_SPACE_SKIP);
	if (options.ignorePunctuation) skips.push(PUNCTUATION_SKIP);
	const between = `(?:${skips.join('|')})*`;
	const body = plainAtomSources(atoms).join(between);
	const before = options.wholeWords || options.matchPrefix ? `(?<![${WORD_CHARACTERS}])` : '';
	const after = options.wholeWords || options.matchSuffix ? `(?![${WORD_CHARACTERS}])` : '';
	return { expression: new RegExp(before + body + after, flags), groupCount: 0 };
}

/** The string offsets where a grapheme cluster starts or ends, so a match never splits one. */
function graphemeBoundaries(text: string): Set<number> {
	const boundaries = new Set<number>([0, text.length]);
	if (typeof Intl.Segmenter === 'function') {
		const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
		for (const part of segmenter.segment(text)) boundaries.add(part.index);
		return boundaries;
	}
	for (let index = 0; index < text.length;) {
		const point = text.codePointAt(index) ?? 0;
		index += point > 0xffff ? 2 : 1;
		while (index < text.length && /\p{Mark}/u.test(text.charAt(index))) index++;
		boundaries.add(index);
	}
	return boundaries;
}

/**
 * Every non-overlapping match of the query in the text, in order. Empty matches are dropped, and
 * a match that starts or ends inside a grapheme cluster is not a match.
 */
export function findMatches(text: string, query: string, options: FindOptions = {}): FindMatch[] {
	const pattern = compileFindPattern(query, options);
	if (!pattern) return [];
	const boundaries = graphemeBoundaries(text);
	const matches: FindMatch[] = [];
	for (const found of text.matchAll(pattern.expression)) {
		const start = found.index;
		const end = start + found[0].length;
		if (end === start || !boundaries.has(start) || !boundaries.has(end)) continue;
		matches.push({
			start,
			end,
			text: found[0],
			groups: Array.from(found, (group) => group ?? ''),
		});
	}
	return matches;
}
