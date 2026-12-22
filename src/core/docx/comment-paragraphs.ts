// The paragraphs of a comment that holds pictures or a table: its text can change, its paragraphs
// cannot be removed or joined, since each stands in a cell or beside a picture.
import { diffText } from '../text/text-diff';
import type { CommentBlock, CommentItem } from './comment-content-model';
import { editedTextRuns } from './edit-text-runs';
import type { Comment } from './model';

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

/**
 * The paragraphs `before` as they are in `text`, an edit of them all: a new line belongs to the
 * paragraph it was typed in. Undefined when a paragraph was removed or joined to another.
 */
export function editedCommentParagraphs(
	before: readonly string[],
	text: string,
): string[] | undefined {
	const old = before.join('\n');
	const count = (value: string) => value.split('\n').length;
	const ends: number[] = [];
	if (count(old) === count(text)) {
		// The same lines, whatever became of their words.
		const lines = text.split('\n');
		let line = 0;
		let offset = -1;
		for (const paragraph of before) {
			for (const last = line + count(paragraph); line < last; line++)
				offset += lines[line]!.length + 1;
			ends.push(offset);
		}
	} else {
		const changes = diffText(old, text);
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
	}
	let start = 0;
	const paragraphs = ends.map((end) => {
		const paragraph = text.slice(start, end);
		start = end + 1;
		return paragraph;
	});
	return paragraphs.join('\n') === text ? paragraphs : undefined;
}

/** `comment` with `text`, or undefined when its paragraphs would not survive the edit. */
export function withCommentParagraphs(comment: Comment, text: string): Comment | undefined {
	const { fixedParagraphs } = comment;
	if (!fixedParagraphs) return { ...comment, text };
	const before = splitCommentParagraphs(comment.text, fixedParagraphs);
	const after = before && editedCommentParagraphs(before, text);
	return after && { ...comment, text, fixedParagraphs: after.map(({ length }) => length) };
}

const paragraphsOf = (blocks: readonly CommentBlock[]): CommentItem[][] =>
	blocks.flatMap((block) =>
		block.kind === 'paragraph' ? [block.items] : block.rows.flat().flatMap(paragraphsOf),
	);
const textOf = (item: CommentItem): string => ('text' in item ? item.text : '');

/**
 * The content read with a comment, with the comment's text as it is now. Undefined when the two
 * cannot be matched: the plain text is shown then.
 */
export function shownCommentContent(
	comment: Comment,
	blocks: readonly CommentBlock[] | undefined,
): readonly CommentBlock[] | undefined {
	if (!blocks) return undefined;
	const items = paragraphsOf(blocks);
	const texts = items.map((own) => own.map(textOf).join(''));
	if (texts.join('\n') === comment.text) return blocks;
	const now =
		comment.fixedParagraphs && splitCommentParagraphs(comment.text, comment.fixedParagraphs);
	if (now?.length !== texts.length) return undefined;
	let at = 0;
	const edited = (own: readonly CommentItem[]): CommentItem[] => {
		const text = now[at++]!;
		if (own.map(textOf).join('') === text) return [...own];
		const runs = own.filter((item) => 'text' in item);
		if (!runs.length) return text ? [...own, { text }] : [...own];
		const values = editedTextRuns(runs.map(textOf), text);
		let run = 0;
		return own.map((item) => ('text' in item ? { ...item, text: values[run++]! } : item));
	};
	const update = (own: readonly CommentBlock[]): CommentBlock[] =>
		own.map((block) =>
			block.kind === 'paragraph'
				? { ...block, items: edited(block.items) }
				: { ...block, rows: block.rows.map((row) => row.map(update)) },
		);
	return update(blocks);
}
