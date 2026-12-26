/**
 * What is on a slide, as the design rules need to know it, or why the slide gets no ideas.
 *
 * PowerPoint documents which slides Designer handles: a title, or a title with content, up to
 * four pictures, and no shapes or text boxes the author drew. This follows it, and is more lenient
 * in one point: a slide without placeholders may have up to two text boxes, the upper one its title.
 *
 * @module pptx/designer/facts
 */
import { isTemplateElement } from '../core/utils/element-utils';
import type { ImagePptxElement, PicturePptxElement, PptxElement } from '../core/types';
import { hasUprightText, isTextElement, paragraphsOf, type DesignParagraph } from './text';
import { DESIGN_DECORATION_NAME, type DesignInput, type NoDesignReason } from './types';

export type DesignPicture = ImagePptxElement | PicturePptxElement;

export interface SlideFacts {
	input: DesignInput;
	/** The slide's elements without what an earlier idea added. */
	elements: PptxElement[];
	title?: PptxElement | undefined;
	/** The subtitle, list or text. */
	body?: PptxElement | undefined;
	/** The body's paragraphs with words. */
	paragraphs: DesignParagraph[];
	pictures: DesignPicture[];
	/** The one chart, table or diagram. */
	object?: PptxElement | undefined;
	/** Footer, date and slide number: they stay where they are. */
	fixed: PptxElement[];
	/** A cover: a title with at most a short subtitle. */
	isCover: boolean;
}

/** More elements than this is no slide to rearrange. */
export const MAX_DESIGN_ELEMENTS = 100;
export const MAX_DESIGN_PICTURES = 4;
/** Smallest picture side, in pixels of the file, that PowerPoint documents for Designer. */
export const MIN_PICTURE_SIDE = 200;
const MAX_PARAGRAPHS = 24;
/** Longer text fits no arrangement, and measuring it again and again would hold up the page. */
const MAX_TEXT = 10_000;
/** Longest text that reads as a title or a subtitle. */
const MAX_LINE = 120;

const TITLES = new Set(['title', 'ctrtitle']);
const BODIES = new Set(['body', 'subtitle', 'obj', '']);
const FIXED = new Set(['ftr', 'dt', 'sldnum', 'hdr']);
const DRAWN = new Set(['connector', 'ink', 'contentPart', 'group']);
const OBJECTS = new Set(['chart', 'table', 'smartArt']);

export function isDesignDecoration(element: PptxElement): boolean {
	return (
		element.type === 'shape' &&
		element.name === DESIGN_DECORATION_NAME &&
		!element.placeholderType &&
		paragraphsOf(element).length === 0
	);
}

const isPicture = (element: PptxElement): element is DesignPicture =>
	element.type === 'image' || element.type === 'picture';

function isPlaceholder(element: PptxElement): boolean {
	return element.placeholderType !== undefined;
}

interface Sorted {
	titles: PptxElement[];
	bodies: PptxElement[];
	boxes: PptxElement[];
	pictures: DesignPicture[];
	objects: PptxElement[];
	fixed: PptxElement[];
}

function sort(elements: readonly PptxElement[]): Sorted | NoDesignReason {
	const sorted: Sorted = {
		titles: [],
		bodies: [],
		boxes: [],
		pictures: [],
		objects: [],
		fixed: [],
	};
	for (const element of elements) {
		if (isTemplateElement(element) || element.hidden) continue;
		const placeholder = element.placeholderType?.toLowerCase();
		if (placeholder !== undefined && FIXED.has(placeholder)) sorted.fixed.push(element);
		else if (isPicture(element)) sorted.pictures.push(element);
		else if (OBJECTS.has(element.type)) sorted.objects.push(element);
		else if (isTextElement(element)) {
			// An empty placeholder shows only a prompt while editing.
			if (paragraphsOf(element).length === 0) {
				if (isPlaceholder(element)) continue;
				return 'drawnShapes';
			}
			if (placeholder !== undefined && TITLES.has(placeholder)) sorted.titles.push(element);
			else if (placeholder !== undefined && BODIES.has(placeholder)) sorted.bodies.push(element);
			else if (element.type === 'text' && !isPlaceholder(element)) sorted.boxes.push(element);
			else return 'drawnShapes';
		} else return DRAWN.has(element.type) ? 'drawnShapes' : 'unsupportedContent';
	}
	return sorted;
}

/** A slide of plain text boxes: the upper one, when it is one short line, is the title. */
function adoptTextBoxes({ titles, bodies, boxes }: Sorted): boolean {
	if (boxes.length === 0) return true;
	if (titles.length + bodies.length > 0 || boxes.length > 2) return false;
	const [upper, lower] = [...boxes].sort((a, b) => a.y - b.y);
	const lines = paragraphsOf(upper!);
	const isTitle = lines.length === 1 && lines[0]!.text.length <= MAX_LINE;
	if (!isTitle && lower) return false;
	(isTitle ? titles : bodies).push(upper!);
	if (lower) bodies.push(lower);
	return true;
}

function isTooSmall(picture: DesignPicture, input: DesignInput): boolean {
	const size = input.pictureSize?.(picture);
	return size !== undefined && (size.width < MIN_PICTURE_SIDE || size.height < MIN_PICTURE_SIDE);
}

const isLocked = ({ locks }: PptxElement): boolean => Boolean(locks?.noMove || locks?.noResize);

/** Read the slide, or say why it gets no ideas. */
export function readSlideFacts(input: DesignInput): SlideFacts | NoDesignReason {
	const elements = input.slide.elements.filter((element) => !isDesignDecoration(element));
	if (elements.length > MAX_DESIGN_ELEMENTS) return 'tooMuchContent';
	const sorted = sort(elements);
	if (typeof sorted === 'string') return sorted;
	if (!adoptTextBoxes(sorted)) return 'drawnShapes';
	const { titles, bodies, pictures, objects, fixed } = sorted;
	const content = [...titles, ...bodies, ...pictures, ...objects];
	if (content.length === 0) return 'empty';
	if (pictures.length > MAX_DESIGN_PICTURES) return 'tooManyPictures';
	if (titles.length > 1 || bodies.length > 1 || objects.length > 1) return 'tooMuchContent';
	if (objects.length > 0 && (bodies.length > 0 || pictures.length > 0)) return 'tooMuchContent';
	if (content.some(isLocked)) return 'locked';
	// A turned frame or text that runs down the slide cannot be fitted into a box as it is.
	if (content.some((element) => element.rotation || !hasUprightText(element)))
		return 'unsupportedContent';
	if (pictures.some((picture) => isTooSmall(picture, input))) return 'pictureTooSmall';
	const body = bodies[0];
	const paragraphs = body ? paragraphsOf(body) : [];
	if (paragraphs.length > MAX_PARAGRAPHS) return 'tooMuchContent';
	const lengths = [...titles, ...bodies].flatMap(paragraphsOf).map(({ text }) => text.length);
	if (lengths.reduce((sum, length) => sum + length, 0) > MAX_TEXT) return 'tooMuchContent';
	const hasOnlyText = pictures.length === 0 && objects.length === 0;
	const isSubtitle = body?.placeholderType?.toLowerCase() === 'subtitle';
	const isShort = paragraphs.length === 1 && paragraphs[0]!.text.length <= MAX_LINE;
	return {
		input,
		elements,
		title: titles[0],
		body,
		paragraphs,
		pictures,
		object: objects[0],
		fixed,
		isCover: hasOnlyText && titles.length > 0 && (!body || isSubtitle || isShort),
	};
}
