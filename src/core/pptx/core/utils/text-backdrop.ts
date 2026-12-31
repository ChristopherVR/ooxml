import type { PptxElement } from '../types/elements';
import type { PptxSlide } from '../types/presentation';
import type { ShapeStyle } from '../types/shape-style';

/** The one colour behind something, `'varied'` for a picture or a gradient, `undefined` for none. */
type Backdrop = string | 'varied' | undefined;

const NO_AREA = new Set(['connector', 'ink']);
const FILLED_BY_STYLE = new Set(['text', 'shape']);

function fillOf(element: PptxElement): Backdrop {
	if (NO_AREA.has(element.type)) {
		return undefined;
	}
	if (!FILLED_BY_STYLE.has(element.type)) {
		return 'varied';
	}
	const style =
		'shapeStyle' in element ? (element.shapeStyle as ShapeStyle | undefined) : undefined;
	const mode = style?.fillMode;
	if (mode === 'none' || style?.fillColor === 'transparent') {
		return undefined;
	}
	const translucent = (style?.fillOpacity ?? 1) < 1;
	if (translucent || mode === 'gradient' || mode === 'pattern' || mode === 'image') {
		return 'varied';
	}
	return style?.fillColor;
}

const overlaps = (a: PptxElement, b: PptxElement): boolean =>
	a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height;

const covers = (outer: PptxElement, inner: PptxElement): boolean =>
	outer.x <= inner.x &&
	outer.y <= inner.y &&
	outer.x + outer.width >= inner.x + inner.width &&
	outer.y + outer.height >= inner.y + inner.height;

/**
 * The colour a text stands on: its own fill, the topmost shape under it, or the slide's background.
 * `undefined` when that is not one colour (a picture, a gradient, the edge of a shape), so that a
 * check says nothing instead of guessing.
 */
export function textBackdrop(
	slide: PptxSlide,
	element: PptxElement,
	slideColor: string,
	isVisible: (element: PptxElement) => boolean,
): string | undefined {
	const single = (fill: string | undefined) => (fill === 'varied' ? undefined : fill);
	const own = fillOf(element);
	if (own) {
		return single(own);
	}
	const below = slide.elements.slice(0, Math.max(0, slide.elements.indexOf(element)));
	for (const other of below.reverse()) {
		const fill = isVisible(other) && overlaps(element, other) ? fillOf(other) : undefined;
		if (fill) {
			return covers(other, element) ? single(fill) : undefined;
		}
	}
	const varied = slide.backgroundImage || slide.backgroundGradient || slide.backgroundPattern;
	return varied ? undefined : slideColor;
}
