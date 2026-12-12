import { fieldResultSpans } from '../docx/field-result-spans';
import type { DocumentModel, TextRun } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { docxBodyParagraphs, docxParagraphs } from './docx';

/**
 * Headless Word reads that locate text and fields, shared by MCP and other adapters. They read
 * every story (body, tables, headers, footers, notes, text boxes) and give each paragraph's id,
 * which names its story (`wordheader1xml-p0`, `fn2-p0`, `txbx5-p0`) as the edit tools take it.
 * A header or footer that several sections share is one part, read once.
 */

/**
 * Bounds on a regular expression search, whose backtracking runs without a time limit: the
 * pattern's length, the characters searched per paragraph (the rest of a longer one is not), the
 * product of the choices its quantifiers and alternatives leave to backtrack over at each
 * position, an unbounded quantifier counting as `unbounded` choices, and the time a search may
 * take in all (checked between paragraphs and matches, since one paragraph's search cannot be
 * interrupted): an accepted pattern can still take a fraction of a second per long paragraph, and
 * a document can hold thousands of them.
 */
export const DOCX_FIND_REGEX_LIMITS = {
	pattern: 200,
	paragraph: 10_000,
	choices: 10_000,
	unbounded: 1000,
	milliseconds: 2000,
} as const;

/**
 * Refuses a pattern whose backtracking can grow faster than the text it searches: a quantified
 * group holding a quantifier or an alternative (`(a+)+`, `(a|b)*`), more than one unbounded
 * quantifier (`a*a*`, `\w+x\w+`), choices past the limit (`\w{1,10}\w+`), or a backreference. The pattern
 * is already valid (`new RegExp` with the `u` flag parsed it).
 */
function checkRegex(source: string): void {
	const refuse = (why: string) => {
		throw new Error(`The regular expression is refused: ${why}`);
	};
	if (source.length > DOCX_FIND_REGEX_LIMITS.pattern)
		refuse(`it is longer than ${DOCX_FIND_REGEX_LIMITS.pattern} characters`);
	// Per open group: whether it holds a quantifier or an alternative, and how many alternatives.
	const groups = [{ varies: false, branches: 1 }];
	let closed: { varies: boolean } | undefined;
	let unbounded = 0;
	let choices = 1;
	for (let i = 0; i < source.length; i++) {
		const char = source[i]!;
		const group = groups.at(-1)!;
		const quantifier = /^(?:[*+?]|\{(\d+)(,(\d*))?\})/u.exec(source.slice(i));
		if (quantifier) {
			const min = quantifier[1] === undefined ? (char === '+' ? 1 : 0) : Number(quantifier[1]);
			const max =
				char === '?'
					? 1
					: char !== '{' || quantifier[3] === ''
						? Infinity
						: quantifier[2] === undefined
							? min
							: Number(quantifier[3]);
			if (closed?.varies && max > 1)
				refuse('a repeated group holds a quantifier or an alternative');
			if (max === Infinity && ++unbounded > 1) refuse('it has more than one unbounded quantifier');
			choices *= max === Infinity ? DOCX_FIND_REGEX_LIMITS.unbounded : max - min + 1;
			group.varies = true;
			i += quantifier[0].length - 1;
			if (source[i + 1] === '?') i++;
			closed = undefined;
			continue;
		}
		closed = undefined;
		if (char === '\\') {
			const next = source[i + 1] ?? '';
			if (/[1-9k]/u.test(next)) refuse('it has a backreference');
			// `\p{...}` and `\u{...}` carry braces that are not a quantifier.
			i += source[i + 2] === '{' && /[pPu]/u.test(next) ? source.indexOf('}', i) - i : 1;
		} else if (char === '[') {
			for (i++; source[i] !== ']'; i++) if (source[i] === '\\') i++;
		} else if (char === '(') {
			groups.push({ varies: false, branches: 1 });
			// `(?:`, `(?=`, `(?!`, `(?<=`, `(?<!` and `(?<name>` open a group: their `?` is no quantifier.
			if (source[i + 1] === '?')
				i =
					source[i + 2] === '<' && !/[=!]/u.test(source[i + 3] ?? '')
						? source.indexOf('>', i)
						: i + (source[i + 2] === '<' ? 3 : 2);
		} else if (char === '|') {
			group.varies = true;
			group.branches++;
		} else if (char === ')') {
			const inner = groups.pop()!;
			choices *= inner.branches;
			if (inner.varies) groups.at(-1)!.varies = true;
			closed = inner;
		}
	}
	choices *= groups[0]!.branches;
	if (choices > DOCX_FIND_REGEX_LIMITS.choices)
		refuse(
			`its quantifiers and alternatives leave more than ${DOCX_FIND_REGEX_LIMITS.choices} choices (an unbounded quantifier counts as ${DOCX_FIND_REGEX_LIMITS.unbounded})`,
		);
}

/** A place in a paragraph: a run and a character offset in its text, in UTF-16 code units. */
export interface DocxRunPosition {
	runIndex: number;
	offset: number;
}

export interface DocxFindOptions {
	/**
	 * Read the text as a JavaScript regular expression rather than literally, within
	 * `DOCX_FIND_REGEX_LIMITS`: patterns that can backtrack catastrophically are refused, and only
	 * the first 10,000 characters of a paragraph are searched.
	 */
	regex?: boolean | undefined;
	matchCase?: boolean | undefined;
	/** At most this many matches are returned (1 to 1000, 100 by default). */
	maxResults?: number | undefined;
}

/** Characters of the paragraph shown on each side of a match. */
const CONTEXT = 40;

/** Text a revision takes out of the document is not there to find. */
const shownText = (run: TextRun): string =>
	run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom' ? '' : run.text;

function bound(max: number, limit: number): number {
	if (!Number.isSafeInteger(max) || max < 1 || max > limit)
		throw new Error(`Return between 1 and ${limit} results per request`);
	return max;
}

/**
 * The passages matching `text` in the paragraphs of every story, in document order (the body and
 * its tables, then headers, footers, notes; text boxes after the paragraph holding them), as
 * Word's Find sees them: a match runs across run boundaries, field codes and deleted text are not
 * searched, field results are. `from` is the first character, `to` the position just after the
 * last one. Bounded by `maxResults`; `total` counts every match, also those past it, and
 * `clipped` the paragraphs a regular expression searched only in part. A regular expression search
 * stops after `DOCX_FIND_REGEX_LIMITS.milliseconds`; `unsearched` counts the paragraphs it did not
 * reach (or finished in part) then.
 */
export async function findDocxText(bytes: Uint8Array, text: string, options: DocxFindOptions = {}) {
	if (!text) throw new Error('The search text is empty');
	const max = bound(options.maxResults ?? 100, 1000);
	const source = options.regex ? text : text.replace(/[\\^$.*+?()[\]{}|/]/gu, '\\$&');
	let pattern: RegExp;
	try {
		pattern = new RegExp(source, options.matchCase ? 'gu' : 'giu');
	} catch (error) {
		throw new Error(`Invalid regular expression: ${(error as Error).message}`, { cause: error });
	}
	if (options.regex) checkRegex(source);
	const { model } = await loadDocx(bytes);
	const paragraphs = docxParagraphs(model);
	const deadline = performance.now() + DOCX_FIND_REGEX_LIMITS.milliseconds;
	const late = () => Boolean(options.regex) && performance.now() > deadline;
	const matches = [];
	let total = 0;
	let clipped = 0;
	let unsearched = 0;
	for (const [index, paragraph] of paragraphs.entries()) {
		if (late()) {
			unsearched = paragraphs.length - index;
			break;
		}
		const texts = paragraph.runs.map(shownText);
		const all = texts.join('');
		const searched =
			options.regex && all.length > DOCX_FIND_REGEX_LIMITS.paragraph
				? (clipped++, all.slice(0, DOCX_FIND_REGEX_LIMITS.paragraph))
				: all;
		const starts: number[] = [];
		let at = 0;
		for (const piece of texts) {
			starts.push(at);
			at += piece.length;
		}
		// The run holding character `char`, or ending at `char` when `end` is set.
		const place = (char: number, end: boolean): DocxRunPosition => {
			const runIndex = texts.findIndex((piece, i) =>
				end
					? starts[i]! < char && char <= starts[i]! + piece.length
					: starts[i]! <= char && char < starts[i]! + piece.length,
			);
			return { runIndex, offset: char - starts[runIndex]! };
		};
		for (const match of searched.matchAll(pattern)) {
			if (late()) {
				unsearched = paragraphs.length - index;
				break;
			}
			if (!match[0]) continue;
			if (++total > max) continue;
			const start = match.index;
			const end = start + match[0].length;
			matches.push({
				paragraphId: paragraph.id,
				from: place(start, false),
				to: place(end, true),
				text: match[0],
				context: {
					before: all.slice(Math.max(0, start - CONTEXT), start),
					after: all.slice(end, end + CONTEXT),
				},
			});
		}
		if (unsearched) break;
	}
	return { matches, total, truncated: total > max, clipped, unsearched, warnings: model.warnings };
}

/**
 * A complex field's instruction as Word shows it with field codes on: a field nested in it shows
 * its own instruction in braces, `IF { MERGEFIELD Status } = "open" "Yes" "No"`. `open` says, for
 * each nested field open at a run, whether that run is past its `separate` marker, and `past`
 * counts those that are, so that deep nesting costs nothing per run.
 */
function instructionOf(runs: readonly TextRun[], from: number, to: number): string {
	let code = '';
	const open: boolean[] = [];
	let past = 0;
	let simple: string | undefined;
	for (const run of runs.slice(from + 1, to)) {
		const hidden = past > 0;
		// Word writes a field nested in an instruction as a simple one, its result as code text.
		const instance = run.field?.simple ? (run.fieldInstanceId ?? run.field.instr) : undefined;
		if (instance !== undefined) {
			if (!hidden && instance !== simple) code += `{ ${run.field!.instr} }`;
		} else if (run.fieldChar === 'begin') {
			if (!hidden) code += '{';
			open.push(false);
		} else if (run.fieldChar === 'end') {
			if (open.pop()) past--;
			if (!past) code += '}';
		} else if (run.fieldChar === 'separate') {
			if (!open.length) break;
			if (!open[open.length - 1]) past++;
			open[open.length - 1] = true;
		} else if (!hidden && run.fieldCode !== undefined) code += run.fieldCode;
		simple = instance;
	}
	return code.trim();
}

/**
 * The text a field shows: its result runs and the results of the fields nested there, not their
 * instructions. The result of a field nested in another's instruction is read as instruction
 * text, so it is taken from there. Reading stops once the text reaches `limit` characters.
 */
function resultOf(runs: readonly TextRun[], limit = Infinity): string {
	let text = '';
	// For each nested field open at a run, whether it is past `separate`; `before` counts those not.
	const open: boolean[] = [];
	let before = 0;
	for (const run of runs) {
		if (text.length >= limit) break;
		if (run.fieldChar === 'begin') {
			open.push(false);
			before++;
		} else if (run.fieldChar === 'end') {
			if (open.pop() === false) before--;
		} else if (run.fieldChar === 'separate') {
			if (open.length && !open[open.length - 1]) before--;
			open[open.length - 1] = true;
		} else if (!before) text += run.fieldCode ?? shownText(run);
	}
	return text;
}

/**
 * The fields of the paragraphs of every story, in document order, an outer field
 * before the fields nested in it: the run that starts each one (its `begin` marker, or the first
 * run of a simple field), its instruction, the text it shows and its id (`TextRun.fieldInstanceId`,
 * as a document loaded from the same bytes gives it, which an editor's `reveal` takes). A field of
 * the body or a table cell whose result spans blocks (a TOC, a merge field whose result is a
 * table) is listed at its `begin` marker with `endParagraphId`, the paragraph of its `end` marker,
 * its result's paragraphs joined by line breaks, read from at most 10,000 runs from its `begin`
 * and cut after 10,000 characters. Bounded by `maxResults` (1 to 10,000, 1,000 by default).
 */
export async function listDocxFields(
	bytes: Uint8Array,
	options: { maxResults?: number | undefined } = {},
) {
	const max = bound(options.maxResults ?? 1000, 10_000);
	const { model } = await loadDocx(bytes);
	const spanning = spanningFields(model);
	const fields = docxParagraphs(model).flatMap(({ id, runs }) =>
		[
			...fieldResultSpans(runs, { resultless: true }).map((span) => {
				const simple = runs[span.from]!.field?.simple === true;
				const fieldInstanceId = runs[span.from]!.fieldInstanceId;
				return {
					paragraphId: id,
					runIndex: span.from,
					...(fieldInstanceId && { fieldInstanceId }),
					instruction: simple ? span.instr : instructionOf(runs, span.from, span.to),
					// A simple field is all result; a complex one's lies between `separate` and `end`.
					result: resultOf(
						simple ? runs.slice(span.from, span.to + 1) : runs.slice(span.insertAt, span.to),
					),
					simple,
				};
			}),
			...(spanning.get(id) ?? []),
		].sort((a, b) => a.runIndex - b.runIndex),
	);
	return {
		fields: fields.slice(0, max).map((field) => ('read' in field ? field.read() : field)),
		total: fields.length,
		truncated: fields.length > max,
		warnings: model.warnings,
	};
}

interface SpanningField {
	paragraphId: string;
	runIndex: number;
	fieldInstanceId: string;
	instruction: string;
	result: string;
	simple: false;
	endParagraphId: string;
}

/**
 * Characters of a spanning field's result that are listed (the rest is cut), and runs read past its
 * `begin` marker to find its instruction and result: as many as `docx_find_text` searches per
 * paragraph, so that listing nested or long fields stays linear in the document.
 */
const SPANNING_LIMIT = DOCX_FIND_REGEX_LIMITS.paragraph;

/**
 * The complex fields of the body and its tables whose `end` marker is in a later paragraph than
 * their `begin` marker, by the paragraph of `begin`, each with `read`, which gives its instruction,
 * the text of its result (a line break between its paragraphs, cut after `SPANNING_LIMIT`
 * characters) and the paragraph where it ends. `read` runs only for the fields that are returned.
 */
function spanningFields(model: DocumentModel) {
	const paragraphs = docxBodyParagraphs(model);
	// Ids are unique per field, so one pass finds every `end`; an unclosed `begin` is not listed.
	const ends = new Map<string, number>();
	paragraphs.forEach((paragraph, at) => {
		for (const run of paragraph.runs)
			if (run.fieldChar === 'end' && run.fieldInstanceId && !ends.has(run.fieldInstanceId))
				ends.set(run.fieldInstanceId, at);
	});
	const found = new Map<string, { runIndex: number; read: () => SpanningField }[]>();
	paragraphs.forEach((paragraph, at) =>
		paragraph.runs.forEach((run, runIndex) => {
			const id = run.fieldInstanceId;
			const last = id === undefined ? undefined : ends.get(id);
			if (run.fieldChar !== 'begin' || !id || last === undefined || last <= at) return;
			const read = (): SpanningField => {
				const runs: TextRun[] = paragraph.runs.slice(runIndex, runIndex + SPANNING_LIMIT);
				for (let index = at + 1; index <= last && runs.length < SPANNING_LIMIT; index++)
					runs.push({ text: '\n' }, ...paragraphs[index]!.runs.slice(0, SPANNING_LIMIT));
				runs.length = Math.min(runs.length, SPANNING_LIMIT);
				const end = runs.findIndex(
					(item) => item.fieldChar === 'end' && item.fieldInstanceId === id,
				);
				const close = end < 0 ? runs.length : end;
				const separate = runs.findIndex(
					(item, index) =>
						index < close && item.fieldChar === 'separate' && item.fieldInstanceId === id,
				);
				return {
					paragraphId: paragraph.id,
					runIndex,
					fieldInstanceId: id,
					instruction: instructionOf(runs, 0, close),
					// The breaks just after `separate` and just before `end` are not part of the text.
					result:
						separate < 0
							? ''
							: resultOf(runs.slice(separate + 1, close), SPANNING_LIMIT + 1)
									.replace(/^\n|\n$/gu, '')
									.slice(0, SPANNING_LIMIT),
					simple: false,
					endParagraphId: paragraphs[last]!.id,
				};
			};
			const listed = found.get(paragraph.id);
			if (listed) listed.push({ runIndex, read });
			else found.set(paragraph.id, [{ runIndex, read }]);
		}),
	);
	return found;
}
