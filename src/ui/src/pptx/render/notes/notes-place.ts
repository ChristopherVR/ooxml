/**
 * Places in a rich notes field as offsets in the text of its notes, where an equation counts as the
 * characters that stand for it. Such a place outlasts a field that is filled again, and text and
 * equations are put there in the notes themselves: a browser that inserts markup splits the
 * paragraph around a locked piece, or puts the caret into it.
 *
 * @module render/notes/notes-place
 */
import type { TextSegment } from 'ooxml-core/pptx';

import { shiftedOffset } from './notes-caret';
import { parseSegmentsFromRichEditor } from './notes-html';
import {
	normalizeSegments,
	paragraphFields,
	segmentsToPlainText,
	withoutParagraphFields,
} from './notes-utils';

export const LOCKED = '[contenteditable="false"]';

/** A selection in the notes, with their text as it was then. */
export interface NotesPlace {
	start: number;
	end: number;
	text: string;
}

/** A character that no text has: it stands for the place while the text is read. */
const MARK = '\ufdd0';

const indexOf = (node: Node): number =>
	Array.prototype.indexOf.call(node.parentNode!.childNodes, node);

/** The offset of a point of `field` in the text of its notes. */
function textOffset(field: HTMLElement, container: Node, at: number): number {
	let [node, offset] = [container, at];
	const element = node instanceof Element ? node : node.parentElement;
	const locked = element?.closest(LOCKED);
	if (locked && locked !== field && field.contains(locked)) {
		[node, offset] = [locked.parentNode!, indexOf(locked) + 1];
	}
	if (node === field) {
		// Between two paragraphs: the start of the next one, or the end of the last.
		const next = field.childNodes[offset];
		const line = next ?? field.lastChild;
		if (line instanceof HTMLElement) [node, offset] = [line, next ? 0 : line.childNodes.length];
	}
	if (node.nodeName === 'BR') [node, offset] = [node.parentNode!, indexOf(node)];
	// The browser ends an empty line with a break that is not in the text.
	if (offset > 0 && offset === node.childNodes.length && node.lastChild!.nodeName === 'BR') {
		offset -= 1;
	}
	const before = field.ownerDocument.createRange();
	before.setStart(field, 0);
	before.setEnd(node, offset);
	const copy = field.ownerDocument.createElement('div');
	copy.append(before.cloneContents());
	let end: Node = copy;
	for (let each = node; each !== field; each = each.parentNode!) end = end.lastChild!;
	if (end instanceof Text) end.appendData(MARK);
	else end.appendChild(field.ownerDocument.createTextNode(MARK));
	return segmentsToPlainText(parseSegmentsFromRichEditor(copy, field)).lastIndexOf(MARK);
}

/** Where `range` is in the notes of `field`, whose text is `text`. */
export function notesPlace(field: HTMLElement, range: Range, text: string): NotesPlace {
	return {
		start: textOffset(field, range.startContainer, range.startOffset),
		end: textOffset(field, range.endContainer, range.endOffset),
		text,
	};
}

/** `place` in `text`, which the notes have by now. */
export function placeIn({ start, end, text: was }: NotesPlace, text: string): NotesPlace {
	return { start: shiftedOffset(start, was, text), end: shiftedOffset(end, was, text), text };
}

/** `segments` up to `offset` and after it; an equation or a field is never cut. */
function cut(
	segments: readonly TextSegment[],
	offset: number,
): [before: TextSegment[], after: TextSegment[]] {
	const before: TextSegment[] = [];
	const after: TextSegment[] = [];
	let at = 0;
	for (const segment of segments) {
		const { length } = segment.isParagraphBreak ? '\n' : segment.text;
		const inside = offset - at;
		if (length <= inside) before.push(segment);
		else if (inside <= 0) after.push(segment);
		else if (segment.equationXml || segment.fieldType) before.push(segment);
		else {
			before.push({ ...segment, text: segment.text.slice(0, inside) });
			after.push({ ...withoutParagraphFields(segment), text: segment.text.slice(inside) });
		}
		at += length;
	}
	return [before, after];
}

/** The segments of `place`, which are those a copy of it has. */
export function segmentsAt(
	segments: readonly TextSegment[],
	{ start, end }: Pick<NotesPlace, 'start' | 'end'>,
): TextSegment[] {
	return cut(cut(segments, end)[0], start)[1];
}

/** `segments` with `inserted` in the place of what is at `place`; `end` is the offset after it. */
export function insertSegments(
	segments: readonly TextSegment[],
	{ start, end }: Pick<NotesPlace, 'start' | 'end'>,
	inserted: readonly TextSegment[],
): { segments: TextSegment[]; end: number } {
	const [before, replaced] = cut(segments, start);
	const after = cut(segments, Math.max(start, end))[1];
	const [first, ...rest] = inserted;
	if (!first) return { segments: [...segments], end: start };
	// What starts a paragraph has its bullet, its level and its indent.
	const isStart = before.length === 0 || before.at(-1)!.isParagraphBreak;
	const starter = isStart ? replaced[0] : undefined;
	const margin = starter?.style.paragraphMarginLeft;
	const head = withoutParagraphFields(first);
	if (starter) Object.assign(head, paragraphFields(starter));
	if (margin !== undefined) head.style.paragraphMarginLeft = margin;
	const added = [...before, head, ...rest];
	const [next, ...others] = after;
	return {
		segments: normalizeSegments([
			...added,
			...(next ? [withoutParagraphFields(next), ...others] : []),
		]),
		end: segmentsToPlainText(normalizeSegments(added)).length,
	};
}

/** The point of a field just filled with `segments` at `offset` of their text. */
export function pointIn(
	field: HTMLElement,
	segments: readonly TextSegment[],
	offset: number,
): [node: Node, offset: number] {
	let at = 0;
	let line = 0;
	let isStart = true;
	for (const [index, segment] of segments.entries()) {
		const { length } = segment.isParagraphBreak ? '\n' : segment.text;
		if (segment.isParagraphBreak) {
			if (at >= offset) break;
			line += 1;
		} else if (offset <= at + length && (offset > at || isStart)) {
			const piece = field.querySelector(`[data-run$=":${index}"]`);
			if (!piece) break;
			if (piece.matches(`br, ${LOCKED}`)) {
				return [piece.parentNode!, indexOf(piece) + (offset > at ? 1 : 0)];
			}
			return [piece.firstChild ?? piece, piece.firstChild ? offset - at : 0];
		}
		isStart = Boolean(segment.isParagraphBreak);
		at += length;
	}
	const paragraph = field.children[line] ?? field;
	return [paragraph, paragraph.firstElementChild?.matches(LOCKED) ? 1 : 0];
}
