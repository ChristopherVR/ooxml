/**
 * What a printed notes or handout page carries beside its slide pictures and notes text: its own
 * header, footer, date and page number, and its artwork. The PDF and the Notes Page view share it.
 *
 * @module utils/print-page-elements
 */
import { isAddedNotesShape } from '../core/builders/notes-page-shape-nodes';
import { isNotesArtworkTextBox } from '../core/runtime/notes-body-shapes';
import type { PptxData, PptxElement, PptxHeaderFooterFlags, PptxSlide } from '../types';

const fieldFlag = {
	hdr: 'hasHeader',
	ftr: 'hasFooter',
	dt: 'hasDateTime',
	sldnum: 'hasSlideNumber',
} as const satisfies Record<string, keyof PptxHeaderFooterFlags>;

/** A shape somebody drew on the page, not one that can stand for its notes. */
const isDrawn = (element: PptxElement): boolean =>
	element.type === 'picture' || isAddedNotesShape(element) || isNotesArtworkTextBox(element.rawXml);

const hasBody = (shapes: readonly PptxElement[]): boolean =>
	shapes.some((shape) => shape.placeholderType?.toLowerCase() === 'body');

/**
 * Whether the page's notes stand in a shape without a placeholder, as some older generators wrote
 * them. A placeholder next to it would hold the same notes again.
 */
export function notesStandInLooseShape(
	slide: Pick<PptxSlide, 'notes' | 'notesSegments' | 'notesShapes'>,
): boolean {
	const shapes = slide.notesShapes ?? [];
	return (
		Boolean(slide.notes || slide.notesSegments?.some(({ text }) => text)) &&
		!hasBody(shapes) &&
		shapes.some((shape) => !shape.placeholderType && !isDrawn(shape))
	);
}

function hasFrame(element: PptxElement): boolean {
	return (
		element.width > 0 &&
		element.height > 0 &&
		Number.isFinite(element.x + element.y + element.width + element.height)
	);
}

/** The elements of `slide`'s notes page, or of the handout page when `isNotes` is false. */
export function printPageElements(
	deck: Pick<PptxData, 'notesMaster' | 'handoutMaster'>,
	slide: PptxSlide,
	isNotes: boolean,
): PptxElement[] {
	const master = isNotes ? deck.notesMaster : deck.handoutMaster;
	const masterElements = master?.elements ?? [];
	// Notes pages opt into fields by carrying a corresponding local placeholder.
	const source = isNotes ? (slide.notesShapes ?? []) : masterElements;
	// The notes are printed from the slide: not from the shape they stand in as well.
	const notesInShape = isNotes && notesStandInLooseShape(slide);
	const elements: PptxElement[] =
		isNotes && slide.notesShowMasterShapes !== false
			? masterElements.filter(
					(element) => !element.placeholderType && !element.hidden && hasFrame(element),
				)
			: [];
	for (const element of source) {
		const role = element.placeholderType?.toLowerCase();
		if (element.hidden) continue;
		if (!role) {
			if (hasFrame(element) && (!notesInShape || isDrawn(element))) elements.push(element);
			continue;
		}
		if (!Object.hasOwn(fieldFlag, role)) continue;
		const flag = fieldFlag[role as keyof typeof fieldFlag];
		if (master?.headerFooter?.[flag] === false) continue;
		if (element.type !== 'shape' && element.type !== 'text') continue;
		const inherited = masterElements.find((item) => item.placeholderType?.toLowerCase() === role);
		const frame = hasFrame(element) ? element : inherited;
		if (!frame || !hasFrame(frame)) continue;
		const base = inherited?.type === 'shape' || inherited?.type === 'text' ? inherited : undefined;
		const textStyle = hasFrame(element)
			? { ...base?.textStyle, ...element.textStyle }
			: base?.textStyle;
		const text = element.text || base?.text || '';
		let textSegments = element.text ? element.textSegments : base?.textSegments;
		// Inherited notes fields can carry a cached value but no local geometry or resolved style.
		if (
			isNotes &&
			frame !== element &&
			textSegments?.length === 1 &&
			base?.textSegments?.length === 1
		)
			textSegments = [{ ...textSegments[0]!, style: base.textSegments[0]!.style }];
		if (!text && !textSegments?.some((segment) => segment.text || segment.fieldType)) continue;
		elements.push({
			...element,
			x: frame.x,
			y: frame.y,
			width: frame.width,
			height: frame.height,
			text,
			textStyle,
			textSegments,
		});
	}
	return elements;
}
