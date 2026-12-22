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
	if (part !== undefined) (slide as MarkedSlide)[PART] = part;
	return slide;
}
