/**
 * The objects a reader can move, size, add and remove on one slide's notes page, and the
 * `notesShapes` each of those edits leaves. The slide picture and the notes stay on the page; the
 * notes master's own artwork is edited in Notes Master view.
 *
 * @module render/notes/notes-page-objects
 */
import { notesStandInLooseShape } from 'ooxml-core/pptx';
import type { PageFrame, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import type { NotesPageLayout } from './notes-page';

export interface NotesPageObject {
	id: string;
	kind: 'slide' | 'notes' | 'object';
	/** Its text or alternative text, to tell it from the others. */
	label: string;
	frame: PageFrame;
	/** A text box made in this view, whose text can still be typed. */
	text?: string | undefined;
}

/** `ooxml-core` writes an object with such an id into the file as a new one. */
const ADDED = 'notes-added-';
const TEXT_BOX = { width: 240, height: 36 };
const MIN_SIZE = 8;

const roleOf = (element: PptxElement) => element.placeholderType?.toLowerCase();
const textOf = (element: PptxElement) => ('text' in element && element.text) || '';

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
		const text = id.startsWith(ADDED) && !roleOf(shape) ? textOf(shape) : undefined;
		const alt = 'altText' in element ? element.altText : undefined;
		return [
			{
				id,
				kind: 'object',
				label: alt || textOf(element) || id,
				frame: { x, y, width, height },
				text,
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

/** `slide.notesShapes` with the text of a box {@link addNotesPageTextBox} made. */
export function setNotesPageText(slide: PptxSlide, id: string, text: string): PptxElement[] {
	return ownShapes(slide).map((shape) =>
		shape.id === id ? ({ ...shape, text, textSegments: undefined } as PptxElement) : shape,
	);
}
