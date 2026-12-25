import type { PptxSlide } from '../types';

/**
 * The slide part that a save gave a slide made in the editor. The slide keeps its own id, so a copy
 * of it needs this to find what it was copied from. A symbol: `{ ...slide }` keeps it, and neither
 * the wire format nor JSON has it.
 */
const PART: unique symbol = Symbol.for('ooxml-core.pptx.slidePart') as never;

type MarkedSlide = PptxSlide & { [PART]?: string };

export function slidePartMark(slide: PptxSlide): string | undefined {
	return (slide as MarkedSlide)[PART];
}

/** Marks `slide`, or leaves it alone when there is nothing to mark it with. */
export function markSlidePart<T extends PptxSlide>(slide: T, part: string | undefined): T {
	return part === undefined ? slide : Object.assign(slide, { [PART]: part });
}

/** `slide`, a copy, is no longer the slide of any part. */
export function unmarkSlidePart<T extends PptxSlide>(slide: T): T {
	delete (slide as MarkedSlide)[PART];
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
