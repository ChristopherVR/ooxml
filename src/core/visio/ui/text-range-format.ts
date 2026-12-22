import type { VisioEdit } from '../edit-commands';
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

/**
 * The shape as `edit`, the edit that stores `draft` as its text, leaves it: a command that formats
 * part of the draft can then follow in the same transaction.
 */
export function visioDraftShape(shape: VisioShape, edit: VisioEdit, draft: string): VisioShape {
	const { plainText, runs, fields, paragraphs } = shape.text;
	const whole = edit.type === 'replace-plain-text';
	const limit = Math.min(plainText.length, draft.length);
	let start = 0;
	while (start < limit && plainText[start] === draft[start]) start++;
	let end = plainText.length;
	const shift = draft.length - end;
	while (end > start && end + shift > start && plainText[end - 1] === draft[end - 1 + shift]) end--;
	const moved = (offset: number) => (offset >= end ? offset + shift : Math.min(offset, start));
	let at = 0;
	return {
		...shape,
		text: {
			...shape.text,
			plainText: draft,
			// Replacing the whole text leaves it in the format of its first run.
			runs: whole
				? runs.slice(0, 1).map((run) => ({ ...run, text: draft }))
				: runs.map((run) => {
						const first = at;
						at += run.text.length;
						// What is typed takes the format of the character before it.
						const typed = start > first ? start <= at : start === 0 && first === 0;
						return {
							...run,
							text:
								run.text.slice(0, Math.max(0, start - first)) +
								(typed ? draft.slice(start, end + shift) : '') +
								run.text.slice(Math.max(0, end - first)),
						};
					}),
			...(fields && {
				fields: fields.map((field) => ({
					...field,
					start: moved(field.start),
					end: moved(field.end),
				})),
			}),
			...(paragraphs && {
				paragraphs: paragraphs.map((item) => ({
					...item,
					start: item.start && moved(item.start),
					end: moved(item.end),
				})),
			}),
		},
	};
}
