/**
 * The objects a reader can move, size, add and remove on one slide's notes page, and the
 * `notesShapes` each of those edits leaves. The slide picture and the notes stay on the page; the
 * notes master's own artwork is edited in Notes Master view.
 *
 * @module render/notes/notes-page-objects
 */
import { isNotesTextBox, notesStandInLooseShape, notesTextBoxText } from 'ooxml-core/pptx';
import type { PageFrame, PptxElement, PptxSlide, TextSegment } from 'ooxml-core/pptx';

import { segmentsBodyText, spliceTextSegments, styleAtOffset } from '../html-text-paste';
import type { NotesPageLayout } from './notes-page';

export interface NotesPageObject {
	id: string;
	kind: 'slide' | 'notes' | 'object';
	/** Its text or alternative text, to tell it from the others. */
	label: string;
	frame: PageFrame;
	/** The text of a text box, where it can be typed. */
	text?: string | undefined;
	/** The size of that text in page pixels, when it has one of its own. */
	fontSize?: number | undefined;
	/** A text box with more than plain text in it, which typing would lose. */
	isFixedText?: boolean | undefined;
}

/** `ooxml-core` writes an object with such an id into the file as a new one. */
const ADDED = 'notes-added-';
const TEXT_BOX = { width: 240, height: 36 };
const MIN_SIZE = 8;

const roleOf = (element: PptxElement) => element.placeholderType?.toLowerCase();
const textOf = (element: PptxElement) => ('text' in element && element.text) || '';

function fontSizeOf(element: PptxElement): number | undefined {
	if (!('textSegments' in element)) return undefined;
	const size =
		element.textSegments?.find(({ style }) => style.fontSize)?.style.fontSize ??
		element.textStyle?.fontSize;
	return size && Number.isFinite(size) && size > 0 ? size : undefined;
}

function placeholder(id: string, role: 'sldimg' | 'body'): PptxElement {
	return {
		id,
		type: 'shape',
		x: 0,
		y: 0,
		width: 0,
		height: 0,
		placeholderType: role,
	} as PptxElement;
}

/**
 * The page's own shapes; a placeholder it only has from the notes master is added to be placed.
 * Not where an older deck keeps its notes in a loose shape: the page would have them twice.
 */
function ownShapes(slide: PptxSlide): PptxElement[] {
	const shapes = [...(slide.notesShapes ?? [])];
	for (const role of notesStandInLooseShape(slide)
		? (['sldimg'] as const)
		: (['sldimg', 'body'] as const)) {
		if (!shapes.some((shape) => roleOf(shape) === role)) {
			shapes.push(placeholder(`${ADDED}${role}`, role));
		}
	}
	return shapes;
}

/** Back to front, as they are painted. */
export function notesPageObjects(slide: PptxSlide, layout: NotesPageLayout): NotesPageObject[] {
	const own = ownShapes(slide);
	const byId = new Map(own.map((shape) => [shape.id, shape]));
	const objects: NotesPageObject[] = layout.page.elements.flatMap((element) => {
		const shape = byId.get(element.id);
		if (!shape) return [];
		const { id, x, y, width, height } = element;
		const text = id.startsWith(ADDED) && !roleOf(shape) ? textOf(shape) : notesTextBoxText(shape);
		const alt = 'altText' in element ? element.altText : undefined;
		return [
			{
				id,
				kind: 'object',
				label: alt || textOf(element) || id,
				frame: { x, y, width, height },
				text,
				fontSize: text === undefined ? undefined : fontSizeOf(shape),
				isFixedText: text === undefined && isNotesTextBox(shape),
			},
		];
	});
	const add = (kind: 'slide' | 'notes', role: string, frame: PageFrame | undefined) => {
		const shape = own.find((item) => roleOf(item) === role);
		if (shape && frame) objects.push({ id: shape.id, kind, label: '', frame });
	};
	add('slide', 'sldimg', layout.slideFrame);
	add('notes', 'body', layout.bodyFrame);
	return objects;
}

/** The frame, kept on the page and no smaller than it can be grabbed. */
export function clampNotesPageFrame(frame: PageFrame, page: NotesPageLayout['size']): PageFrame {
	const width = Math.min(Math.max(frame.width, MIN_SIZE), page.width);
	const height = Math.min(Math.max(frame.height, MIN_SIZE), page.height);
	return {
		x: Math.min(Math.max(frame.x, 0), page.width - width),
		y: Math.min(Math.max(frame.y, 0), page.height - height),
		width,
		height,
	};
}

/** `slide.notesShapes` with one object at `frame`. */
export function placeNotesPageObject(
	slide: PptxSlide,
	id: string,
	frame: PageFrame,
): PptxElement[] {
	return ownShapes(slide).map((shape) => (shape.id === id ? { ...shape, ...frame } : shape));
}

/** `slide.notesShapes` without one object. */
export function removeNotesPageObject(slide: PptxSlide, id: string): PptxElement[] {
	return ownShapes(slide).filter(
		(shape) => shape.id !== id || ['sldimg', 'body'].includes(roleOf(shape) ?? ''),
	);
}

/** `slide.notesShapes` with an empty text box in the middle of the page, and its id. */
export function addNotesPageTextBox(
	slide: PptxSlide,
	page: NotesPageLayout['size'],
): { shapes: PptxElement[]; id: string } {
	const shapes = ownShapes(slide);
	const used = new Set(shapes.map((shape) => shape.id));
	// Not a number to count on: two people can each add a box to one page.
	let id: string;
	do id = `${ADDED}${Math.random().toString(36).slice(2, 10)}`;
	while (used.has(id));
	const box = {
		id,
		type: 'text',
		x: Math.round((page.width - TEXT_BOX.width) / 2),
		y: Math.round((page.height - TEXT_BOX.height) / 2),
		...TEXT_BOX,
		text: '',
		locks: { txBox: true },
	} as PptxElement;
	return { shapes: [...shapes, box], id };
}

/** Runs whose text from `start` on is `before`, with `text` there: what stays keeps its look. */
function retypedRuns(
	runs: readonly TextSegment[],
	start: number,
	before: string,
	text: string,
): TextSegment[] {
	if (before === text) return [...runs];
	const most = Math.min(before.length, text.length);
	let head = 0;
	while (head < most && before[head] === text[head]) head++;
	let tail = 0;
	while (head + tail < most && before.at(-1 - tail) === text.at(-1 - tail)) tail++;
	const style = styleAtOffset(runs, start + head);
	const added = text
		.slice(head, text.length - tail)
		.split('\n')
		.flatMap((line, index): TextSegment[] => [
			...(index > 0 ? [{ text: '\n', isParagraphBreak: true, style: { ...style } }] : []),
			...(line ? [{ text: line, style: { ...style } }] : []),
		]);
	return spliceTextSegments(runs, start + head, start + before.length - tail, added);
}

/**
 * The runs of a box with another text, paragraph by paragraph as the file is written: two words
 * changed far apart leave the look of what stands between them.
 */
function runsWithText(
	runs: readonly TextSegment[],
	before: string,
	text: string,
): TextSegment[] | undefined {
	if (segmentsBodyText(runs) !== before) return undefined;
	const old = before.split('\n');
	const lines = text.split('\n');
	const most = Math.min(old.length, lines.length);
	let head = 0;
	while (head < most && old[head] === lines[head]) head++;
	let tail = 0;
	while (head + tail < most && old.at(-1 - tail) === lines.at(-1 - tail)) tail++;
	const was = old.slice(head, old.length - tail);
	const now = lines.slice(head, lines.length - tail);
	const pairs = Math.min(was.length, now.length);
	/** Where the paragraph `index` starts. */
	const startOf = (index: number) =>
		old.slice(0, index).reduce((sum, line) => sum + line.length + 1, 0);
	const joined = (added: string[]) => added.map((line) => `\n${line}`).join('');
	// From the end, so the places before stay where they are. First what is not one for one.
	const end = head + pairs;
	let next =
		end > 0
			? retypedRuns(runs, startOf(end) - 1, joined(was.slice(pairs)), joined(now.slice(pairs)))
			: retypedRuns(
					runs,
					0,
					was.map((line) => `${line}\n`).join(''),
					now.map((line) => `${line}\n`).join(''),
				);
	for (let index = pairs - 1; index >= 0; index--) {
		next = retypedRuns(next, startOf(head + index), was[index]!, now[index]!);
	}
	return next;
}

/** `slide.notesShapes` with the text of a box that {@link NotesPageObject.text} offers. */
export function setNotesPageText(slide: PptxSlide, id: string, text: string): PptxElement[] {
	return ownShapes(slide).map((shape) => {
		if (shape.id !== id) return shape;
		const runs = 'textSegments' in shape ? shape.textSegments : undefined;
		return {
			...shape,
			text,
			textSegments: runs && runsWithText(runs, textOf(shape), text),
		} as PptxElement;
	});
}
