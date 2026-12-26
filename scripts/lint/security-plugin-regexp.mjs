/**
 * A cheap structural check for the regular expressions CodeQL's `js/redos` reports: a group repeated
 * without bound whose body can match the same text in more than one way, so a failing match
 * backtracks through exponentially many splits. Two shapes:
 *
 * - a nested repetition: every part of the repeated group that must match is one unbounded
 *   repetition (`(a+)+`, `(a*)*`, `(\w+\s?)+`, `(?:x+){2,}`);
 * - an overlapping alternation: two alternatives of the repeated group made of single characters
 *   that can all be one and the same character (`(a|a)+`, `(a|aa)*`, `(\w|\d)+`).
 *
 * It is syntactic and approximate (it does not prove ambiguity, like CodeQL does), so it errs
 * towards these shapes and leaves alternatives that start differently (`(?:\\.|[^"\\])*`) alone.
 * Used by `security/no-exponential-regexp` in `security-plugin.mjs`.
 */

/** @typedef {{ min: number, max: number }} Quantifier */
/** @typedef {{ kind: 'char' | 'group' | 'zero', source: string, alternatives?: Term[][], capture?: boolean }} Atom */
/** @typedef {{ atom: Atom, quantifier?: Quantifier }} Term */

const UNBOUNDED = Number.POSITIVE_INFINITY;

/** Parses `pattern` into alternatives of terms, or undefined when it is not a pattern this reads. */
export function parsePattern(pattern) {
	let i = 0;
	const fail = () => {
		throw new SyntaxError('unreadable');
	};

	const readClass = () => {
		const start = i;
		i++; // [
		if (pattern[i] === '^') i++;
		if (pattern[i] === ']') i++;
		while (i < pattern.length && pattern[i] !== ']') {
			if (pattern[i] === '\\') i++;
			else if (pattern[i] === '[') fail(); // v-flag set syntax: not read
			i++;
		}
		if (pattern[i] !== ']') fail();
		i++;
		return pattern.slice(start, i);
	};

	const readEscape = () => {
		const start = i;
		i++; // backslash
		const char = pattern[i];
		if (char === undefined) fail();
		if (char === 'b' || char === 'B') {
			i++;
			return { kind: 'zero', source: pattern.slice(start, i) };
		}
		if (/[1-9]/.test(char) || char === 'k') fail(); // backreferences: not read
		if (char === 'u' && pattern[i + 1] === '{') i = pattern.indexOf('}', i) + 1 || fail();
		else if (char === 'u') i += 5;
		else if (char === 'x') i += 3;
		else if (char === 'c') i += 2;
		else if ((char === 'p' || char === 'P') && pattern[i + 1] === '{')
			i = pattern.indexOf('}', i) + 1 || fail();
		else i++;
		return { kind: 'char', source: pattern.slice(start, i) };
	};

	const readQuantifier = () => {
		const char = pattern[i];
		let quantifier;
		if (char === '*') quantifier = { min: 0, max: UNBOUNDED };
		else if (char === '+') quantifier = { min: 1, max: UNBOUNDED };
		else if (char === '?') quantifier = { min: 0, max: 1 };
		else if (char === '{') {
			const match = /^\{(\d+)(,(\d*))?\}/.exec(pattern.slice(i));
			if (!match) return undefined;
			const min = Number(match[1]);
			const max = match[2] === undefined ? min : match[3] === '' ? UNBOUNDED : Number(match[3]);
			i += match[0].length - 1;
			quantifier = { min, max };
		} else return undefined;
		i++;
		if (pattern[i] === '?') i++; // lazy
		return quantifier;
	};

	const readAlternatives = () => {
		const alternatives = [[]];
		while (i < pattern.length && pattern[i] !== ')') {
			const char = pattern[i];
			if (char === '|') {
				alternatives.push([]);
				i++;
				continue;
			}
			let atom;
			if (char === '(') {
				const start = i;
				i++;
				let capture = true;
				let zero = false;
				if (pattern[i] === '?') {
					capture = false;
					const head = /^\?(?::|=|!|<=|<!|<[A-Za-z_$][\w$]*>|[ims-]+:)/.exec(pattern.slice(i));
					if (!head) fail();
					zero = /^\?(?:=|!|<=|<!)$/.test(head[0]);
					if (head[0].startsWith('?<') && !zero) capture = true;
					i += head[0].length;
				}
				const inner = readAlternatives();
				if (pattern[i] !== ')') fail();
				i++;
				atom = {
					kind: zero ? 'zero' : 'group',
					source: pattern.slice(start, i),
					alternatives: inner,
					capture,
				};
			} else if (char === '[') {
				atom = { kind: 'char', source: readClass() };
			} else if (char === '\\') {
				atom = readEscape();
			} else if (char === '^' || char === '$') {
				i++;
				atom = { kind: 'zero', source: char };
			} else if ('*+?{'.includes(char) && !(char === '{' && !/^\{\d/.test(pattern.slice(i)))) {
				fail(); // a quantifier with nothing to repeat
			} else {
				i++;
				atom = { kind: 'char', source: char };
			}
			const quantifier = readQuantifier();
			alternatives.at(-1).push(quantifier ? { atom, quantifier } : { atom });
		}
		return alternatives;
	};

	try {
		const alternatives = readAlternatives();
		return i === pattern.length ? alternatives : undefined;
	} catch {
		return undefined;
	}
}

const minOf = (term) => term.quantifier?.min ?? 1;
const unbounded = (term) => term.quantifier?.max === UNBOUNDED;

/** Whether `term` repeats without bound by itself: `x+`, or a plain or optional group holding only that. */
function repeats(term) {
	if (unbounded(term)) return true;
	if ((term.quantifier && term.quantifier.max > 1) || term.atom.kind !== 'group') return false;
	return term.atom.alternatives.some(onlyRepetition);
}

/** Whether every part of `sequence` that must match is a single unbounded repetition. */
function onlyRepetition(sequence) {
	const parts = sequence.filter((term) => term.atom.kind !== 'zero');
	if (!parts.some(repeats)) return false;
	const required = parts.filter((term) => minOf(term) > 0);
	return required.length === 0 || (required.length === 1 && repeats(required[0]));
}

// The characters an overlap is looked for in: printable ASCII, the common white space and a letter
// outside ASCII.
const SAMPLE = [
	...Array.from({ length: 0x7f - 0x20 }, (_, n) => String.fromCharCode(0x20 + n)),
	'\t',
	'\n',
	'\r',
	'é',
];

/** The sample characters a single-character atom matches. */
function charsOf(atom, flags) {
	const extra = flags.replace(/[^imsuv]/g, '').replace('v', 'u');
	for (const mode of [extra, extra.replace('u', '')]) {
		try {
			const test = new RegExp(`^(?:${atom.source})$`, mode);
			return new Set(SAMPLE.filter((char) => test.test(char)));
		} catch {
			// try again without the u flag
		}
	}
	return new Set();
}

/** The atoms of an alternative made only of single characters (any quantifier), else undefined. */
function singleChars(sequence) {
	const parts = sequence.filter((term) => term.atom.kind !== 'zero');
	if (!parts.length || parts.some((term) => term.atom.kind !== 'char')) return undefined;
	return parts.map((term) => term.atom);
}

/** Whether two alternatives of single characters can all be one and the same character. */
function overlapping(left, right, flags) {
	const sets = [...left, ...right].map((atom) => charsOf(atom, flags));
	const [first, ...rest] = sets;
	return [...first].some((char) => rest.every((set) => set.has(char)));
}

/** The first repeated group of `alternatives` with an exponential shape, with the reason. */
function findShape(alternatives, flags) {
	for (const sequence of alternatives) {
		for (const term of sequence) {
			const { atom } = term;
			if (atom.kind !== 'group' && atom.kind !== 'zero') continue;
			if (atom.alternatives && unbounded(term) && atom.kind === 'group') {
				if (atom.alternatives.some(onlyRepetition)) {
					return { group: `${atom.source}`, reason: 'nested' };
				}
				const simple = atom.alternatives.map(singleChars);
				for (let a = 0; a < simple.length; a++) {
					for (let b = a + 1; b < simple.length; b++) {
						if (simple[a] && simple[b] && overlapping(simple[a], simple[b], flags)) {
							return { group: atom.source, reason: 'overlap' };
						}
					}
				}
			}
			const inner = atom.alternatives && findShape(atom.alternatives, flags);
			if (inner) return inner;
		}
	}
	return undefined;
}

/**
 * The exponential shape of a regular expression source, `{ group, reason }` with `reason` one of
 * `nested` or `overlap`, or undefined when it has neither (or is not a pattern this reads).
 */
export function exponentialShape(pattern, flags = '') {
	if (!/\)(?:[*+]|\{\d+,)/.test(pattern)) return undefined;
	const alternatives = parsePattern(pattern);
	return alternatives && findShape(alternatives, flags);
}

/** Whether two single-character atoms can match one and the same character. */
function sharesChar(left, right, flags) {
	if (left.source === right.source) return true;
	const chars = charsOf(right, flags);
	return [...charsOf(left, flags)].some((char) => chars.has(char));
}

/** The first run pair of `sequence` (searching groups too) that can trade characters. */
function findRunPair(alternatives, flags) {
	for (const sequence of alternatives) {
		for (let a = 0; a < sequence.length; a++) {
			const term = sequence[a];
			if (term.atom.alternatives) {
				const inner = findRunPair(term.atom.alternatives, flags);
				if (inner) return inner;
			}
			if (term.atom.kind !== 'char' || !unbounded(term)) continue;
			for (let b = a + 1; b < sequence.length; b++) {
				const next = sequence[b];
				if (next.atom.kind !== 'char') break;
				if (unbounded(next) && sharesChar(term.atom, next.atom, flags)) {
					return { left: term, right: next, between: sequence.slice(a + 1, b) };
				}
				if (minOf(next) > 0) break;
			}
		}
	}
	return undefined;
}

const termSource = (term) => {
	const { quantifier } = term;
	if (!quantifier) return term.atom.source;
	const { min, max } = quantifier;
	const suffix =
		max === UNBOUNDED
			? min === 0
				? '*'
				: min === 1
					? '+'
					: `{${min},}`
			: min === 0 && max === 1
				? '?'
				: min === max
					? `{${min}}`
					: `{${min},${max}}`;
	return `${term.atom.source}${suffix}`;
};

/**
 * Two unbounded runs that can match the same character with nothing but optional characters
 * between them (`\d+\.?\d*`, `\d*\d+`, `\s*,?\s*`), as `{ runs }` naming them, or undefined. When
 * the optional part is skipped, a long run of that character can be split between the two runs in
 * as many ways as it is long, at every start position: CodeQL reports this as
 * `js/polynomial-redos`. Used by `security/no-adjacent-overlapping-runs` in `security-plugin.mjs`.
 */
export function adjacentRunsShape(pattern, flags = '') {
	if (!/[*+}]/.test(pattern)) return undefined;
	const alternatives = parsePattern(pattern);
	const pair = alternatives && findRunPair(alternatives, flags);
	if (!pair) return undefined;
	return { runs: [pair.left, ...pair.between, pair.right].map(termSource).join('') };
}

/** Whether a zero-width atom stops a match from starting anywhere: `^`, `\b`, `\B` or a lookbehind. */
const anchors = (atom) => atom.source === '^' || /^\\[bB]$|^\(\?<[=!]/.test(atom.source);

/**
 * An optional group of `sequence`'s leading part (only optional and zero-width terms before it,
 * searching required leading groups too) one of whose alternatives opens with an unbounded run of
 * single characters that a required term must follow, or undefined.
 */
function findLeadingTrap(alternatives) {
	for (const sequence of alternatives) {
		for (const term of sequence) {
			const { atom } = term;
			if (atom.kind === 'zero') {
				if (anchors(atom)) break;
				continue;
			}
			if (atom.kind === 'group' && minOf(term) === 0 && !unbounded(term)) {
				if (atom.alternatives.some(trapsRun)) return term;
			} else if (atom.kind === 'group' && minOf(term) > 0) {
				const inner = findLeadingTrap(atom.alternatives);
				if (inner) return inner;
			}
			if (minOf(term) > 0) break;
		}
	}
	return undefined;
}

/** Whether `sequence` opens with an unbounded run of single characters followed by a required term. */
function trapsRun(sequence) {
	const parts = sequence.filter((term) => term.atom.kind !== 'zero');
	const first = parts[0];
	if (!first || first.atom.kind !== 'char' || !unbounded(first)) return false;
	return parts.slice(1).some((term) => minOf(term) > 0);
}

/**
 * An unanchored pattern whose leading optional group opens with an unbounded run that something
 * required must follow (`-?(?:\d*\.)?\d+`, `(?:\s+,)?x`), as `{ group }`, or undefined. From every
 * character of a long run the group's run takes the rest of it before its required part fails, so a
 * global or unanchored search does quadratic work: CodeQL reports it as `js/polynomial-redos`
 * ("many repetitions of '0'"). Sticky patterns and those that start at `^`, `\b` or a lookbehind
 * cannot start inside the run. Used by `security/no-adjacent-overlapping-runs`.
 */
export function leadingTrapShape(pattern, flags = '') {
	if (flags.includes('y') || !/[*+}]/.test(pattern)) return undefined;
	const alternatives = parsePattern(pattern);
	const term = alternatives && findLeadingTrap(alternatives);
	return term && { group: termSource(term) };
}

const isAnchor = (term) => term?.atom.source === '^' || term?.atom.source === '$';

/** Whether a `^` or `$` stands anywhere but first in the first or last in the last alternative. */
function hasInteriorAnchor(alternatives, left = true, right = true) {
	return alternatives.some((sequence, a) =>
		sequence.some((term, t) => {
			const first = left && a === 0 && t === 0;
			const last = right && a === alternatives.length - 1 && t === sequence.length - 1;
			if (isAnchor(term)) return !first && !last;
			return !!term.atom.alternatives && hasInteriorAnchor(term.atom.alternatives, first, last);
		}),
	);
}

/** Whether a letter stands in `sequence` as itself, in a class or in a group (`\\d` is none). */
const hasLetters = (sequence) =>
	sequence.some(({ atom }) =>
		atom.alternatives
			? atom.alternatives.some(hasLetters)
			: /[a-z]/i.test(atom.source.replace(/\\(?:[pP]\{[^}]*\}|.)/gu, '')),
	);

/** `^(...)` or `(...)$`: the group says how far the anchor reaches, so its side is meant. */
const isAnchoredGroup = (sequence) =>
	sequence.length === 2 && sequence.some(isAnchor) && sequence.some((t) => t.atom.kind === 'group');

/**
 * A choice of which only the first alternative starts at `^`, or only the last ends at `$`
 * (`^a|b|c`, read as `(?:^a)|b|c`), as `{ side, alternative }`, or undefined. It follows CodeQL's
 * `js/regex/missing-regexp-anchor`: not when another alternative is anchored too, one is empty or
 * holds no letters, the loose ones say where they stop with `\b` or a lookaround, or the anchored
 * one is a group. Used by `security/no-misleading-regexp-anchor` in `security-plugin.mjs`.
 */
export function misleadingAnchorShape(pattern) {
	if (!pattern.includes('|') || !/[$^]/.test(pattern)) return undefined;
	const alternatives = parsePattern(pattern);
	if (!alternatives || alternatives.length < 2) return undefined;
	if (alternatives.some((sequence) => !sequence.length)) return undefined;
	if (hasInteriorAnchor(alternatives)) return undefined;
	const single = (sequence) => sequence.length === 1 && sequence[0].atom.kind === 'group';
	if (alternatives.some(isAnchoredGroup) && !alternatives.some(single)) return undefined;
	const shape = (side, anchored, loose, pseudo) =>
		hasLetters(anchored) && loose.some(hasLetters) && !loose.some(pseudo)
			? { side, alternative: anchored.map(termSource).join('') }
			: undefined;
	const first = alternatives[0];
	const last = alternatives.at(-1);
	return (
		(first[0].atom.source === '^' &&
			shape('start', first, alternatives.slice(1), ([term]) =>
				/^\\[bB]$|^\(\?<[=!]/.test(term.atom.source),
			)) ||
		(last.at(-1).atom.source === '$' &&
			shape('end', last, alternatives.slice(0, -1), (sequence) =>
				/^\\[bB]$|^\(\?[=!]/.test(sequence.at(-1).atom.source),
			)) ||
		undefined
	);
}
