import { getOmmlMathColor, getOmmlMathFontSize } from '../../math/omml-color';
import { drawOmmlTree } from '../../math/omml-svg';
import type { SvgEquationDrawing } from './svg-text-runs';

/**
 * Draws a slide equation at the size its own runs name, else at `size` pixels, times `scale`.
 * A tree it cannot read gives `undefined`. Loaded on demand.
 */
export function drawPptxEquation(
	equation: Record<string, unknown>,
	size: number,
	scale = 1,
): SvgEquationDrawing | undefined {
	try {
		const points = getOmmlMathFontSize(equation);
		const pixels = points === undefined ? size : (points * 4 * scale) / 3;
		const drawing = drawOmmlTree(equation, Math.min(pixels, 4000), '', {
			display: 'm:oMathPara' in equation,
		});
		return drawing && { ...drawing, color: getOmmlMathColor(equation) };
	} catch {
		// Deeper than the layout can follow, or not Office Math.
		return undefined;
	}
}
