// The paragraphs of a comment that holds pictures or a table: its text can change, its paragraphs
// cannot be removed or joined, since each stands in a cell or beside a picture.
import { diffText } from '../text/text-diff';
import { MAX_COMMENT_SVG, type CommentBlock, type CommentItem } from './comment-content-model';
import { editedTextRuns } from './edit-text-runs';
import { commentRunsText, sliceCommentRuns } from './comment-runs';
import { isWordNavigableHref } from './hyperlink';
import type { Comment, CommentDisplayRun } from './model';

/** `text` cut into the paragraphs `lengths` names, or undefined when it does not fit them. */
export function splitCommentParagraphs(
	text: string,
	lengths: readonly number[],
): string[] | undefined {
	const paragraphs: string[] = [];
	let start = 0;
	for (const [index, length] of lengths.entries()) {
		const end = start + length;
		if (end > text.length || (index + 1 < lengths.length && text[end] !== '\n')) return undefined;
		paragraphs.push(text.slice(start, end));
		start = end + 1;
	}
	return start === text.length + 1 ? paragraphs : undefined;
}

const lineCount = (text: string): number => text.split('\n').length;

/** Where the paragraphs end in `text`, by what changed. Undefined when a paragraph mark went. */
function endsByChange(before: readonly string[], text: string): number[] | undefined {
	const old = before.join('\n');
	const changes = diffText(old, text);
	const ends: number[] = [];
	let next = 0;
	let shift = 0;
	let position = -1;
	for (const paragraph of before) {
		position += paragraph.length + 1;
		if (position === old.length) break;
		while (next < changes.length && changes[next]!.fromEnd <= position) {
			shift = changes[next]!.toEnd - changes[next]!.fromEnd;
			next++;
		}
		// What is put in right before the mark stays in its paragraph; this change takes it away.
		if (next < changes.length && changes[next]!.fromStart <= position) return undefined;
		ends.push(position + shift);
	}
	ends.push(text.length);
	return ends;
}

/** The same line by line, only when most lines stand unchanged where they were. */
function endsByLine(before: readonly string[], text: string): number[] | undefined {
	const old = before.join('\n').split('\n');
	const lines = text.split('\n');
	const same = lines.filter((line, index) => line === old[index]).length;
	if (old.length !== lines.length || same * 2 <= lines.length) return undefined;
	let line = 0;
	let offset = -1;
	return before.map((paragraph) => {
		for (const last = line + lineCount(paragraph); line < last; line++)
			offset += lines[line]!.length + 1;
		return offset;
	});
}

/**
 * The paragraphs `before` as they are in `text`, an edit of them all: a new line belongs to the
 * paragraph it was typed in. Undefined when a paragraph was removed or joined to another.
 */
export function editedCommentParagraphs(
	before: readonly string[],
	text: string,
): string[] | undefined {
	const ends = endsByChange(before, text) ?? endsByLine(before, text);
	if (!ends) return undefined;
	let start = 0;
	const paragraphs = ends.map((end) => {
		const paragraph = text.slice(start, end);
		start = end + 1;
		return paragraph;
	});
	return paragraphs.join('\n') === text ? paragraphs : undefined;
}

/**
 * The paragraphs `before` where `text` is all of them but some left out whole: those stay, blank,
 * for the cell or picture they hold. Undefined when it is another edit, when equal paragraphs
 * leave open which one went, or when only blank ones did, which nothing could show.
 */
function clearedParagraphs(before: readonly string[], text: string): string[] | undefined {
	const lines = `${text}\n`;
	const kept = new Set<number>();
	let start = 0;
	for (const [index, paragraph] of before.entries())
		if (start < lines.length && lines.startsWith(`${paragraph}\n`, start)) {
			kept.add(index);
			start += paragraph.length + 1;
		}
	if (start !== lines.length) return undefined;
	let end = lines.length;
	for (let index = before.length - 1; index >= 0; index--) {
		const from = end - before[index]!.length - 1;
		const matches = from >= 0 && lines.startsWith(`${before[index]!}\n`, from);
		if (matches !== kept.has(index)) return undefined;
		if (matches) end = from;
	}
	const after = before.map((paragraph, index) => (kept.has(index) ? paragraph : ''));
	return after.some((paragraph, index) => paragraph !== before[index]) ? after : undefined;
}

/**
 * `text` over the paragraphs of a comment that keeps all of them, whatever the edit was: where their
 * places are not certain each takes one line and the last the rest, so that no text is lost.
 */
export function placedCommentParagraphs(before: readonly string[], text: string): string[] {
	const placed = editedCommentParagraphs(before, text) ?? clearedParagraphs(before, text);
	if (placed) return placed;
	const lines = text.split('\n');
	return before.map((_, index) =>
		index + 1 < before.length ? (lines[index] ?? '') : lines.slice(index).join('\n'),
	);
}

/**
 * `comment` with `text`, or undefined when its paragraphs would not survive the edit. Paragraphs
 * left out whole stay blank, so the comment's new text can hold blank lines `text` does not.
 */
export function withCommentParagraphs(comment: Comment, text: string): Comment | undefined {
	const { fixedParagraphs } = comment;
	if (!fixedParagraphs) return { ...comment, text };
	const before = splitCommentParagraphs(comment.text, fixedParagraphs);
	const after =
		before && (editedCommentParagraphs(before, text) ?? clearedParagraphs(before, text));
	return (
		after && {
			...comment,
			text: after.join('\n'),
			fixedParagraphs: after.map(({ length }) => length),
		}
	);
}

const paragraphsOf = (blocks: readonly CommentBlock[]): CommentItem[][] =>
	blocks.flatMap((block) =>
		block.kind === 'paragraph' ? [block.items] : block.rows.flat().flatMap(paragraphsOf),
	);
const textOf = (item: CommentItem): string => ('text' in item ? item.text : '');

const MAX_SHOWN = 20_000;
const MAX_DEPTH = 8;

/** Whether `value`, which another editor may have written, is content the pane can draw. */
function isCommentContent(value: unknown): value is readonly CommentBlock[] {
	let left = MAX_SHOWN;
	const list = (items: unknown, accepts: (item: Record<string, unknown>) => boolean): boolean =>
		Array.isArray(items) &&
		(left -= items.length) >= 0 &&
		items.every((item) => item !== null && typeof item === 'object' && accepts(item));
	const optional = (own: unknown, type: 'string') => own === undefined || typeof own === type;
	const isItem = (item: Record<string, unknown>): boolean => {
		if (!('picture' in item))
			return (
				typeof item.text === 'string' && (item.link === undefined || isWordNavigableHref(item.link))
			);
		const picture = item.picture as Record<string, unknown> | null;
		return (
			picture !== null &&
			typeof picture === 'object' &&
			Number.isFinite(picture.widthPx) &&
			Number.isFinite(picture.heightPx) &&
			[picture.partName, picture.contentType, picture.altText].every((own) =>
				optional(own, 'string'),
			) &&
			(picture.svg === undefined ||
				(typeof picture.svg === 'string' && picture.svg.length <= MAX_COMMENT_SVG))
		);
	};
	const isList = (blocks: unknown, depth: number): boolean =>
		list(blocks, (block) => {
			if (block.kind === 'paragraph') return list(block.items, isItem);
			return (
				block.kind === 'table' &&
				depth < MAX_DEPTH &&
				list(
					block.rows,
					(row) =>
						Array.isArray(row) &&
						(left -= row.length) >= 0 &&
						row.every((cell) => isList(cell, depth + 1)),
				)
			);
		});
	return isList(value, 0);
}

/**
 * The content read with a comment, with the comment's text as it is now. Undefined when the two
 * cannot be matched, or when a co-author's editor wrote it in another shape: the plain text is
 * shown then.
 */
export function shownCommentContent(
	comment: Comment,
	blocks: readonly CommentBlock[] | undefined,
): readonly CommentBlock[] | undefined {
	if (!isCommentContent(blocks)) return undefined;
	const items = paragraphsOf(blocks);
	const texts = items.map((own) => own.map(textOf).join(''));
	const { displayRuns } = comment;
	const formatted =
		displayRuns && commentRunsText(displayRuns) === comment.text ? displayRuns : undefined;
	if (texts.join('\n') === comment.text && !formatted) return blocks;
	const now =
		texts.join('\n') === comment.text
			? texts
			: comment.fixedParagraphs && splitCommentParagraphs(comment.text, comment.fixedParagraphs);
	if (now?.length !== texts.length) return undefined;
	let at = 0;
	let start = 0;
	/** The text of a paragraph's items, with the formatting it has now. */
	const pieces = (item: CommentDisplayRun, text: string, from: number): CommentItem[] =>
		formatted ? sliceCommentRuns(formatted, from, from + text.length) : [{ ...item, text }];
	const edited = (own: readonly CommentItem[]): CommentItem[] => {
		const text = now[at++]!;
		let from = start;
		start += text.length + 1;
		const runs = own.filter((item) => 'text' in item);
		if (!runs.length) return text ? [...own, ...pieces({ text }, text, from)] : [...own];
		const values = editedTextRuns(runs.map(textOf), text);
		let run = 0;
		return own.flatMap((item) => {
			if (!('text' in item)) return [item];
			const value = values[run++]!;
			from += value.length;
			return pieces(item, value, from - value.length);
		});
	};
	const update = (own: readonly CommentBlock[]): CommentBlock[] =>
		own.map((block) =>
			block.kind === 'paragraph'
				? { ...block, items: edited(block.items) }
				: { ...block, rows: block.rows.map((row) => row.map(update)) },
		);
	return update(blocks);
}
