import { evaluatePresetShape } from '../../geometry/preset-shape-evaluator';
import type { PptxElement, ShapePptxElement } from '../core/types/elements';

/** A text rectangle narrower or lower than this holds no glyph; the whole box is used instead. */
const MIN_CONTENT_PX = 8;

export interface SvgTextAreaInsets {
	left: number;
	top: number;
	right: number;
	bottom: number;
}

/**
 * How far the shape's text rectangle (`a:rect`) lies inside its box, which the body insets add to.
 * The preset rectangles were measured against PowerPoint (`preset-text-rect.test.ts`). A freeform's
 * is used when its edges are numbers in the path's own space, not guides.
 */
export function svgTextArea(element: PptxElement): SvgTextAreaInsets | undefined {
	if (element.type !== 'shape' && element.type !== 'text') return undefined;
	const { width, height } = element;
	let edges: { l: number; t: number; r: number; b: number } | undefined;
	const {
		customGeometryTextRect: custom,
		pathWidth,
		pathHeight,
		customGeometryPaths,
	} = element.type === 'shape' ? element : ({} as Partial<ShapePptxElement>);
	if (custom && pathWidth && pathHeight && pathWidth > 0 && pathHeight > 0) {
		const edge = (value: string | undefined, scale: number) =>
			value?.trim() ? Number(value) * scale : Number.NaN;
		edges = {
			l: edge(custom.l, width / pathWidth),
			t: edge(custom.t, height / pathHeight),
			r: edge(custom.r, width / pathWidth),
			b: edge(custom.b, height / pathHeight),
		};
	} else if (element.shapeType && !customGeometryPaths?.length) {
		edges = evaluatePresetShape(
			element.shapeType === 'oval' ? 'ellipse' : element.shapeType,
			width,
			height,
			element.shapeAdjustments,
		)?.textRect;
	}
	if (!edges || !Object.values(edges).every(Number.isFinite)) return undefined;
	const clamp = (value: number, limit: number) => Math.max(0, Math.min(value, limit));
	const left = clamp(edges.l, width);
	const top = clamp(edges.t, height);
	const right = width - clamp(edges.r, width);
	const bottom = height - clamp(edges.b, height);
	return width - left - right < MIN_CONTENT_PX || height - top - bottom < MIN_CONTENT_PX
		? undefined
		: { left, top, right, bottom };
}
