// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Blocks that differ only by empty runs. Word leaves runs with properties and no content
// (`<w:r><w:rPr>…</w:rPr></w:r>`, for example around a table of contents' page numbers), and the
// editor does not keep them: a paragraph read back from the editor has lost them without any edit.
// Such a paragraph is the source paragraph, so the writer keeps its source XML (and the body splice
// leaves it out) instead of rewriting it.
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

/** Whether two blocks (or paragraphs) are the same once empty runs are left out. */
export function equivalentBlocks(a: unknown, b: unknown): boolean {
	return deepEqual(a, b) || deepEqual(withoutEmptyRuns(a), withoutEmptyRuns(b));
}
