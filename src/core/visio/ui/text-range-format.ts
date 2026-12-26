import type { VisioEdit } from '../edit-commands';
import type { VisioFormatRange, VisioTextFormatEdit } from '../edit-formatting-commands';
import { textExtraCharacterKeys } from '../edit-formatting-text-commands';
import type { VisioParagraph, VisioShape, VisioTextRun } from '../model';
import {
	visioTextDialogValues,
	type VisioTextDialogPatch,
	type VisioTextDialogValues,
} from './text-dialog';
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

/** Displayed characters that take a character format of their own. */
export interface VisioFormattedSpan {
	start: number;
	end: number;
	patch: Pick<
		VisioTextFormatEdit,
		| 'bold'
		| 'italic'
		| 'underline'
		| 'strikethrough'
		| 'fontFamily'
		| 'fontSize'
		| 'fontColor'
		| 'fontColorTheme'
		| (typeof textExtraCharacterKeys)[number]
	>;
}

const formattedRun = (run: VisioTextRun, patch: VisioFormattedSpan['patch']): VisioTextRun => {
	const {
		fontSize,
		fontColor,
		fontColorTheme: _,
		fontTransparency,
		textCase,
		textPosition,
		...same
	} = patch;
	const next: VisioTextRun = {
		...run,
		...same,
		...(fontSize !== undefined && { fontSize: fontSize / 72 }),
		...(fontColor !== undefined && { color: fontColor }),
		...(fontTransparency !== undefined && { opacity: Math.max(0, 1 - fontTransparency / 100) }),
	};
	if (textCase === 'normal') delete next.textCase;
	else if (textCase !== undefined) next.textCase = textCase;
	if (textPosition === 'normal') delete next.position;
	else if (textPosition !== undefined) next.position = textPosition;
	return next;
};

/** The shape as the spans' formats leave its runs, before they are stored. */
export function visioFormattedSpansShape(
	shape: VisioShape,
	spans: readonly VisioFormattedSpan[],
): VisioShape {
	let runs = shape.text.runs;
	for (const { start, end, patch } of spans) {
		let at = 0;
		runs = runs.flatMap((run) => {
			const { text } = run;
			const from = Math.max(0, Math.min(text.length, start - at));
			const to = Math.max(from, Math.min(text.length, end - at));
			at += text.length;
			if (from === to) return [run];
			return [
				{ ...run, text: text.slice(0, from) },
				formattedRun({ ...run, text: text.slice(from, to) }, patch),
				{ ...run, text: text.slice(to) },
			].filter((part) => part.text);
		});
	}
	return runs === shape.text.runs ? shape : { ...shape, text: { ...shape.text, runs } };
}

/**
 * The shape as if its one run were the character typed next at `caret`: formatted as the character
 * before it, or the first one at the start of the text, and by `patch`.
 */
export function visioCaretShape(
	shape: VisioShape,
	caret: number,
	patch: VisioFormattedSpan['patch'] = {},
): VisioShape {
	const paragraph = visioTextRangeShape(shape, caret, caret);
	const at = Math.max(1, caret);
	const { fontFamily, fontSize, color, bold, italic, underline, strikethrough } = shape.text;
	const run = visioTextRangeShape(shape, at - 1, at).text.runs[0] ?? {
		text: '',
		fontFamily,
		fontSize,
		color,
		bold: !!bold,
		italic: !!italic,
		underline: !!underline,
		...(strikethrough !== undefined && { strikethrough }),
	};
	return { ...paragraph, text: { ...paragraph.text, runs: [formattedRun(run, patch)] } };
}

const CHARACTER_KEYS: ReadonlySet<string> = new Set([
	'fontSize',
	'fontFamily',
	'fontColor',
	'fontColorTheme',
	'bold',
	'italic',
	'underline',
	'strikethrough',
	...textExtraCharacterKeys,
]);

/** Split a Text dialog patch into character properties (for the next typed text) and paragraph/text-block properties. */
export function splitVisioCharacterPatch(patch: VisioTextDialogPatch): {
	character: VisioFormattedSpan['patch'];
	rest: VisioTextDialogPatch;
} {
	const character: Record<string, unknown> = {};
	const rest: Record<string, unknown> = {};
	for (const [key, value] of Object.entries(patch)) {
		if (value === undefined) continue;
		if (CHARACTER_KEYS.has(key)) character[key] = value;
		else rest[key] = value;
	}
	return {
		character: character as VisioFormattedSpan['patch'],
		rest: rest as VisioTextDialogPatch,
	};
}

/**
 * The Text dialog's values for the text between two offsets: the first selected character and the
 * first paragraph it is in. An insertion point selects no characters, so those are the shape's.
 */
export function visioTextRangeDialogValues(
	shape: VisioShape,
	start: number,
	end: number,
): VisioTextDialogValues {
	const part = visioTextRangeShape(shape, start, end);
	return visioTextDialogValues(
		start === end ? { ...part, text: { ...part.text, runs: shape.text.runs } } : part,
	);
}

/**
 * The commands that apply a Text dialog's changes while the text between two offsets is selected:
 * character properties go to those characters, paragraph properties and tab stops to the paragraphs
 * they are in, and the text block belongs to the whole shape. An insertion point selects no
 * characters, so character properties go to all of the text then.
 */
export function visioTextRangeEdits(
	pageId: string,
	shape: VisioShape,
	start: number,
	end: number,
	patch: VisioTextDialogPatch,
): VisioTextFormatEdit[] {
	const target = { type: 'format-text' as const, pageId, shapeId: shape.id };
	if (!shape.text.plainText) return [{ ...target, ...patch }];
	const range = visioFormatRange(shape, start, end);
	if (range.end > range.start) return [{ ...target, ...patch, range }];
	const pick = (character: boolean) =>
		Object.fromEntries(
			Object.entries(patch).filter(([key]) => CHARACTER_KEYS.has(key) === character),
		);
	const characters = pick(true);
	const rest = pick(false);
	return [
		...(Object.keys(characters).length ? [{ ...target, ...characters }] : []),
		...(Object.keys(rest).length ? [{ ...target, ...rest, range }] : []),
	];
}

/**
 * The shape as `edit`, the edit that stores `draft` as its text, leaves it: a command that formats
 * part of the draft can then follow in the same transaction.
 */
export function visioDraftShape(
	shape: VisioShape,
	edit: Pick<VisioEdit, 'type'>,
	draft: string,
): VisioShape {
	const { plainText, runs, fields, paragraphs } = shape.text;
	const whole = edit.type === 'replace-plain-text';
	const limit = Math.min(plainText.length, draft.length);
	let start = 0;
	while (start < limit && plainText[start] === draft[start]) start++;
	let end = plainText.length;
	const shift = draft.length - end;
	while (end > start && end + shift > start && plainText[end - 1] === draft[end - 1 + shift]) end--;
	const moved = (offset: number) => (offset >= end ? offset + shift : Math.min(offset, start));
	const typed = draft.slice(start, end + shift);
	const line = typed.indexOf('\n') + 1 || typed.length;
	const runAt = (offset: number) => {
		let at = 0;
		const index = runs.findIndex((run) => offset < (at += run.text.length));
		return index < 0 ? runs.length - 1 : index;
	};
	// What is typed takes the format of the characters it replaces, or of the character before it in
	// its paragraph; text after a new line break takes that of the character after it.
	const inside = start === end && start > 0 && plainText[start - 1] !== '\n';
	const first = runAt(inside ? start - 1 : start);
	const last = runAt(end);
	let at = 0;
	const kept = whole
		? runs.slice(0, 1).map((run) => ({ ...run, text: draft }))
		: runs
				.map((run, index) => {
					const from = at;
					at += run.text.length;
					return {
						...run,
						text:
							run.text.slice(0, Math.max(0, start - from)) +
							(index === first ? typed.slice(0, line) : '') +
							(index === last ? typed.slice(line) : '') +
							run.text.slice(Math.max(0, end - from)),
					};
				})
				.filter((run, index) => run.text || !runs[index]!.text);
	return {
		...shape,
		text: {
			...shape.text,
			plainText: draft,
			// Replacing the whole text leaves it in the format of its first run.
			runs: kept,
			...(fields && {
				fields: fields.map((field) => ({
					...field,
					start: moved(field.start),
					end: moved(field.end),
				})),
			}),
			...(paragraphs?.length && {
				paragraphs: draftParagraphs(paragraphs, draft, (offset) =>
					offset >= end + shift && (offset > start || !typed)
						? offset - shift
						: Math.min(offset, start),
				),
			}),
		},
	};
}

/** The paragraphs of `draft`, each in the format of the one its first character comes from. */
function draftParagraphs(
	paragraphs: readonly VisioParagraph[],
	draft: string,
	source: (offset: number) => number,
): VisioParagraph[] {
	const result: VisioParagraph[] = [];
	let index = 0;
	for (let start = 0; ;) {
		const newline = draft.indexOf('\n', start);
		const end = newline < 0 ? draft.length : newline;
		while (index + 1 < paragraphs.length && paragraphs[index + 1]!.start <= source(start)) index++;
		result.push({ ...paragraphs[index]!, start, end });
		if (newline < 0) return result;
		start = end + 1;
	}
}
