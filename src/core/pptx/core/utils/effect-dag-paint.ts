import type { EffectDagPaint, EffectPaintGraph } from '../types/effect-dag';
import type { ShapeStyle } from '../types/shape-style';

/**
 * The style fields an effect of the shape itself sets, without the source nodes kept for saving.
 * `effectListXml` counts: a shape with a DAG has none until an effect is picked or taken away, also
 * where the DAG had nothing of that kind (No Shadow).
 */
const EFFECT_FIELD =
	/^effectListXml$|^(?:shadow|innerShadow|presetShadow|glow|softEdge|reflection|blur|dag|shapeFillOverlay)(?!.*Xml$)/u;

/** The effect fields of a style that holds an effect DAG, to compare with later. */
export function effectFieldsOf(style: ShapeStyle): EffectDagPaint['loaded'] {
	return Object.fromEntries(
		Object.entries(style).filter(([key, value]) => value !== undefined && EFFECT_FIELD.test(key)),
	);
}

/** Whether a style still has the effects its `a:effectDag` was loaded with. */
export function effectDagAsLoaded(style: ShapeStyle): boolean {
	const loaded = style.effectDagPaint?.loaded;
	if (!loaded) return false;
	const now = effectFieldsOf(style);
	return [...new Set([...Object.keys(loaded), ...Object.keys(now)])].every(
		(key) => now[key] === loaded[key] || JSON.stringify(now[key]) === JSON.stringify(loaded[key]),
	);
}

/** The effect graph to paint for a style: none once one of its effects was edited. */
export function effectPaintGraphOf(style: ShapeStyle | undefined): EffectPaintGraph | undefined {
	return style?.effectDagPaint?.graph && effectDagAsLoaded(style)
		? style.effectDagPaint.graph
		: undefined;
}
