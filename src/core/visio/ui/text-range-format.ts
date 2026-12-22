import type { VisioFormatRange } from '../edit-formatting-commands';
import type { VisioShape } from '../model';
import { visioTextSource } from './text-draft';

/** The offsets with every field they cut into taken whole. */
function wholeFields(shape: VisioShape, start: number, end: number): [number, number] {
	for (const field of shape.text.fields ?? []) {
		if (start > field.start && start < field.end) start = field.start;
		if (end > field.start && end < field.end) end = field.end;
	}
	return [start, Math.max(start, end)];
}

/** The part of a `format-text` command that limits it to the displayed text between two offsets. */
export function visioFormatRange(shape: VisioShape, start: number, end: number): VisioFormatRange {
	const { source, toSource } = visioTextSource(shape.text);
	const [from, to] = wholeFields(shape, start, end);
	return { start: toSource(from), end: toSource(to), expectedText: source };
}

/**
 * The shape as if the text between two offsets were all it had: its runs and paragraphs are those
 * the range touches, so the state of a selection is read as the state of a shape is.
 */
export function visioTextRangeShape(shape: VisioShape, start: number, end: number): VisioShape {
	const [from, to] = wholeFields(shape, start, end);
	let at = 0;
	const runs = shape.text.runs.filter((run) => {
		const first = at;
		at += run.text.length;
		return first < to && at > from;
	});
	const paragraphs = shape.text.paragraphs?.filter((item) =>
		from === to ? item.start <= from && item.end >= from : item.start < to && item.end >= from,
	);
	return {
		...shape,
		text: { ...shape.text, runs, ...(paragraphs ? { paragraphs } : {}) },
	};
}
