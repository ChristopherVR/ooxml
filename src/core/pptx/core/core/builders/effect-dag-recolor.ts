import { parseDrawingColor, parseDrawingColorOpacity } from '../../color/color-utils';
import type { ShapeStyle, XmlObject } from '../../types';
import { effectDagAsLoaded, effectFieldsOf } from '../../utils/effect-dag-paint';
import { PptxEffectDagExtractor } from './PptxEffectDagExtractor';

const EMU_PER_PX = 9525;

/**
 * `recolored`, which is `style` with its colours moved to another theme, with its untouched effect
 * DAG read again in the new colours. The DAG keeps its theme references in the file, so a theme
 * change is not an edit of it. An edited DAG is a list of effects by now and stays `recolored`.
 */
export function recolorEffectDag(
	style: ShapeStyle,
	recolored: ShapeStyle,
	colorMap: Readonly<Record<string, string>>,
): ShapeStyle {
	const { effectDagXml, effectDagPaint } = style;
	if (!effectDagXml || !effectDagPaint || !effectDagAsLoaded(style)) {
		return recolored;
	}
	const slots = Object.fromEntries(
		Object.entries(colorMap).map(([slot, color]) => [slot.toLowerCase(), color]),
	);
	const read = new PptxEffectDagExtractor({
		emuPerPx: EMU_PER_PX,
		parseColor: (node) => parseDrawingColor(node, slots),
		extractColorOpacity: parseDrawingColorOpacity,
		ensureArray: (value) =>
			(Array.isArray(value) ? value : value === undefined ? [] : [value]) as XmlObject[],
	}).extractEffectDagStyle({ 'a:effectDag': effectDagXml });
	const graph = effectDagPaint.graph && read.effectDagPaint?.graph;
	const next: ShapeStyle = {
		...recolored,
		...read,
		effectDagXml,
		...(style.effectDagTree && { effectDagTree: style.effectDagTree }),
		...(style.effectDagApproximations && {
			effectDagApproximations: style.effectDagApproximations,
		}),
	};
	next.effectDagPaint = { loaded: effectFieldsOf(next), ...(graph && { graph }) };
	return next;
}
