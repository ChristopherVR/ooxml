import type { PptxSlide } from '../types';

/**
 * The slide part that a save gave a slide made in the editor. The slide keeps its own id, so a copy
 * of it needs this to find what it was copied from. A symbol: `{ ...slide }` keeps it, and neither
 * the wire format nor JSON has it.
 */
const PART: unique symbol = Symbol.for('ooxml-core.pptx.slidePart') as never;

// Like a part mark, a removal belongs to this editor session alone. A room or JSON document
// cannot request deletion of a shape that another editor added to a layout.
const REMOVED: unique symbol = Symbol.for('ooxml-core.pptx.removedTemplateShapes') as never;
type MarkedSlide = PptxSlide & { [PART]?: string; [REMOVED]?: readonly string[] };

export function removedTemplateShapes(slide: PptxSlide): readonly string[] | undefined {
	return (slide as MarkedSlide)[REMOVED];
}

export function withRemovedTemplateShapes(slide: PptxSlide, ids: readonly string[]): PptxSlide {
	const marked: MarkedSlide = { ...slide, isDirty: true, [REMOVED]: ids };
	return marked;
}

export function slidePartMark(slide: PptxSlide): string | undefined {
	return (slide as MarkedSlide)[PART];
}

/** Marks the editor's own `slide`; a copy is marked with {@link withSlidePartOf}. */
export function markSlidePart(slide: PptxSlide, part: string): void {
	(slide as MarkedSlide)[PART] = part;
}

/**
 * `copy` with the mark of `slide`, which it was copied from. A new object, so that nothing is written
 * to one that was looked up by an index from outside.
 */
export function withSlidePartOf<T extends PptxSlide>(copy: T, slide: PptxSlide): T {
	const part = slidePartMark(slide);
	const removed = removedTemplateShapes(slide);
	if (part === undefined && !removed) return copy;
	return {
		...copy,
		...(part !== undefined && { [PART]: part }),
		...(removed && { [REMOVED]: removed }),
	};
}

/** `slide`, a copy, is no longer the slide of any part. */
export function unmarkSlidePart<T extends PptxSlide>(slide: T): T {
	delete (slide as MarkedSlide)[PART];
	delete (slide as MarkedSlide)[REMOVED];
	return slide;
}

const ORIGIN: unique symbol = Symbol.for('ooxml-core.pptx.slideOrigin') as never;

/**
 * Say that `copy` is saved in place of the editor's slide `origin`: what a save sets on the copy has
 * to reach that slide. A copy of a marked copy follows it to the same slide. Not enumerable, so that
 * no other copy has it by accident.
 */
export function markSlideOrigin<T extends PptxSlide>(copy: T, origin: PptxSlide): T {
	return Object.defineProperty(copy, ORIGIN, { value: slideOrigin(origin) ?? origin });
}

export function slideOrigin(slide: PptxSlide): PptxSlide | undefined {
	return (slide as PptxSlide & { [ORIGIN]?: PptxSlide })[ORIGIN];
}
