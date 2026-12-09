// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Blocks that differ only by empty runs. Word leaves runs with properties and no content
// (`<w:r><w:rPr>…</w:rPr></w:r>`, for example around a table of contents' page numbers), and the
// editor does not keep them: a paragraph read back from the editor has lost them without any edit.
// Such a paragraph is the source paragraph, so the writer keeps its source XML (and the body splice
// leaves it out) instead of rewriting it. So is a paragraph whose run came back in two pieces with
// the same properties (a format change rejected on part of it).
import { deepEqual } from './deep-equal';
import { positionText } from './inline-marker-positions';
import type { TextRun } from './model';

/** A run that shows nothing and marks nothing: no text, object, field part, comment or control. */
function isEmptyRun(run: TextRun): boolean {
	return (
		positionText(run) === '' &&
		!run.commentIds?.length &&
		!run.contentControl &&
		!run.outerContentControls &&
		!run.link &&
		!run.formField &&
		!run.symbol &&
		!run.symbols &&
		!run.positionalTab &&
		!run.revision
	);
}

/** An empty properties snapshot (`<w:rPr/>`), which a rejected format change leaves: no properties. */
const EMPTY_PROPERTIES = /^<w:rPr(?:\s+xmlns(?::\w+)?="[^"]*")*\s*\/>$/;

/** `run` without an empty restored properties snapshot. */
function withoutEmptySnapshot(run: TextRun): TextRun {
	if (
		run.restoredRunPropertiesXml === undefined ||
		!EMPTY_PROPERTIES.test(run.restoredRunPropertiesXml)
	)
		return run;
	const { restoredRunPropertiesXml: _empty, ...rest } = run;
	return rest;
}

/** Run content that a join would change: offsets into the text, objects, field parts, markers. */
const NOT_JOINED = [
	'literalSoftHyphens',
	'symbol',
	'symbols',
	'positionalTab',
	'break',
	'noteReference',
	'noteMark',
	'noteSeparator',
	'field',
	'fieldInstanceId',
	'fieldFlags',
	'fieldChar',
	'fieldCode',
	'formField',
	'image',
	'equation',
	'revision',
	'formatRevision',
	'commentIds',
	'contentControl',
	'outerContentControls',
	'bidiControls',
] satisfies readonly (keyof TextRun)[];

/** Whether `next` continues `run`: plain text runs that differ by nothing but their text. */
function continues(run: TextRun, next: TextRun): boolean {
	if (typeof run.text !== 'string' || typeof next.text !== 'string') return false;
	if (NOT_JOINED.some((key) => run[key] !== undefined || next[key] !== undefined)) return false;
	const { text: _a, ...a } = run;
	const { text: _b, ...b } = next;
	return deepEqual(a, b);
}

/** A paragraph's runs without empty runs, empty restored snapshots or splits between equal runs. */
function canonicalRuns(runs: readonly TextRun[]): TextRun[] {
	const result: TextRun[] = [];
	for (const each of runs) {
		if (isEmptyRun(each)) continue;
		const run = withoutEmptySnapshot(each);
		const last = result.at(-1);
		if (last && continues(last, run))
			result[result.length - 1] = { ...last, text: last.text + run.text };
		else result.push(run);
	}
	return result;
}

/**
 * `value` with every paragraph's runs in canonical form: empty runs left out, and a run split in
 * two with the same properties (as a rejected format change gives it back) joined again.
 */
function withoutEmptyRuns(value: unknown): unknown {
	if (Array.isArray(value)) return value.map(withoutEmptyRuns);
	if (!value || typeof value !== 'object') return value;
	const entries = Object.entries(value).map(([key, item]) => {
		if (key === 'runs' && Array.isArray(item) && (value as { type?: unknown }).type === 'paragraph')
			return [key, canonicalRuns(item as TextRun[])];
		return [key, withoutEmptyRuns(item)];
	});
	return Object.fromEntries(entries);
}

/** Whether two blocks (or paragraphs) are the same once their runs are in canonical form. */
export function equivalentBlocks(a: unknown, b: unknown): boolean {
	return deepEqual(a, b) || deepEqual(withoutEmptyRuns(a), withoutEmptyRuns(b));
}
