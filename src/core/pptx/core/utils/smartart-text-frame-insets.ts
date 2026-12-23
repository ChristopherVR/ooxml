/**
 * The body insets that put a shape's text where its SmartArt text box was, for a diagram converted
 * to plain shapes: a shape has no text box of its own, only insets from its preset's text area.
 */
import type { LayoutRect } from '../../../diagram/layout/smartart-layout-types';
import { evaluatePresetShape } from '../../../geometry/preset-shape-evaluator';
import type { ShapePptxElement, TextStyle } from '../types';

/**
 * How far each edge of `frame` lies inside the text area of `element`, before the shape's turn;
 * negative where the frame reaches past it.
 */
export function textFrameEdges(element: ShapePptxElement, frame: LayoutRect) {
	const { x, y, width, height } = element;
	const area = evaluatePresetShape(
		element.shapeType ?? 'rect',
		width,
		height,
		element.shapeAdjustments ?? {},
	)?.textRect ?? { l: 0, t: 0, r: width, b: height };
	return {
		left: frame.x - x - area.l,
		top: frame.y - y - area.t,
		right: x + area.r - frame.x - frame.width,
		bottom: y + area.b - frame.y - frame.height,
	};
}

export function textFrameInsets(element: ShapePptxElement, frame: LayoutRect): TextStyle {
	// The words of a turned shape turn with it, so no inset places them.
	if (element.rotation) return {};
	const edges = textFrameEdges(element, frame);
	const inset = (value: number): number => Math.max(0, Math.round(value));
	return {
		bodyInsetLeft: inset(edges.left),
		bodyInsetTop: inset(edges.top),
		bodyInsetRight: inset(edges.right),
		bodyInsetBottom: inset(edges.bottom),
	};
}
