// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Blocks that differ only by the empty runs the editor leaves out. Word leaves runs with properties
// and no content (`<w:r><w:rPr>…</w:rPr></w:r>`, for example around a table of contents' page
// numbers), and the editor does not keep them: a paragraph read back from the editor has lost them
// without any edit. Such a paragraph is the source paragraph, so the writer keeps its source XML
// (and the body splice leaves it out) instead of rewriting it.
//
// The comparison is one way: only the source side loses its empty runs. An empty run the edited
// model holds (one inserted, or one whose formatting changed) still makes the blocks differ.
import { deepEqual } from './deep-equal';
import { positionText } from './inline-marker-positions';
import type { TextRun } from './model';

/**
 * A run that shows nothing and carries nothing but formatting: no text or object, and none of the
 * structure or history a run can hold (field, comment, control, link, symbol, bidi wrapper or
 * tracked change, including a formatting revision).
 */
function isEmptyRun(run: TextRun): boolean {
	return (
		positionText(run) === '' &&
		!run.commentIds?.length &&
		!run.contentControl &&
		!run.outerContentControls &&
		!run.link &&
		!run.field &&
		!run.fieldInstanceId &&
		!run.fieldFlags &&
		!run.formField &&
		!run.symbol &&
		!run.symbols &&
		!run.positionalTab &&
		!run.bidiControls?.length &&
		!run.revision &&
		!run.insertion &&
		!run.formatRevision
	);
}

/** `value` with the empty runs of every paragraph in it left out. */
function withoutEmptyRuns(value: unknown): unknown {
	if (Array.isArray(value)) return value.map(withoutEmptyRuns);
	if (!value || typeof value !== 'object') return value;
	const entries = Object.entries(value).map(([key, item]) => {
		if (key === 'runs' && Array.isArray(item) && (value as { type?: unknown }).type === 'paragraph')
			return [key, (item as TextRun[]).filter((run) => !isEmptyRun(run))];
		return [key, withoutEmptyRuns(item)];
	});
	return Object.fromEntries(entries);
}

/**
 * Whether the edited block (or paragraph) `next` is the source block `source`, or the source with
 * only its empty runs left out, as the editor gives it back.
 */
export function equivalentBlocks(next: unknown, source: unknown): boolean {
	return deepEqual(next, source) || deepEqual(next, withoutEmptyRuns(source));
}
