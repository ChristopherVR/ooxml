/**
 * The body insets that put a shape's text where its SmartArt text box was, for a diagram converted
 * to plain shapes: a shape has no text box of its own, only insets from its preset's text area.
 */
import type { LayoutRect } from '../../../diagram/layout/smartart-layout-types';
import { evaluatePresetShape } from '../../../geometry/preset-shape-evaluator';
import type { ShapePptxElement, TextStyle } from '../types';

export function textFrameInsets(element: ShapePptxElement, frame: LayoutRect): TextStyle {
	// The words of a turned shape turn with it, so no inset places them.
	if (element.rotation) return {};
	const { x, y, width, height } = element;
	const area = evaluatePresetShape(
		element.shapeType ?? 'rect',
		width,
		height,
		element.shapeAdjustments ?? {},
	)?.textRect ?? { l: 0, t: 0, r: width, b: height };
	const inset = (value: number): number => Math.max(0, Math.round(value));
	return {
		bodyInsetLeft: inset(frame.x - x - area.l),
		bodyInsetTop: inset(frame.y - y - area.t),
		bodyInsetRight: inset(x + area.r - frame.x - frame.width),
		bodyInsetBottom: inset(y + area.b - frame.y - frame.height),
	};
}
