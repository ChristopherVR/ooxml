/**
 * Where a node's words go when they do not simply fill its upright box: the `dsp:txXfrm` a saved
 * drawing holds. The `tx` algorithm's `autoTxRot` (ECMA-376 Part 1, 21.4.7.5) decides how the
 * words follow a turned shape. Measured on the drawings Office caches for its own layouts:
 *
 * - `upr`, the default: the words are turned back by the whole quarter turns nearest to the
 *   shape's turn, so an arrow at 120 degrees holds words at 30 ("Diverging Arrows");
 * - `grav`: the words turn with the shape, and by a further half turn where they would otherwise
 *   be upside down ("Diverging Radial"'s arrows, "Picture Accent List"'s side label);
 * - `none`: the words turn with the shape.
 */
import { evaluatePresetShape } from '../../geometry/preset-shape-evaluator';
import { labelTurn, normalTurn, turnedAbout } from '../../geometry/turned-rect';
import type { RenderedRectNode } from '../layout/smartart-layout-types';
import type { EngineNode } from './engine-node';
import { presetAdjustments } from './shape-adjust';
import { shapeTransform } from './shape-transform';

const PX_PER_PT = 96 / 72;

/** How far the words of a shape turned by `rotation` are turned relative to it. */
export function labelCounterTurn(rotation: number, autoTxRot = 'upr'): number {
	const turn = normalTurn(rotation);
	if (autoTxRot === 'upr') return -(Math.round(turn / 90) % 4) * 90;
	return autoTxRot === 'grav' && turn > 90 && turn < 270 ? 180 : 0;
}

/**
 * The words' own rectangle (pixels) for `node`: always for a node that only places words
 * (`wordsOnly`), and for a drawn one when it is turned. `undefined` leaves them in the shape.
 */
export function labelFrame(node: EngineNode, wordsOnly: boolean): RenderedRectNode['textFrame'] {
	const shape = shapeTransform(node);
	if (!shape || (!wordsOnly && shape.rotation === 0)) return undefined;
	const type = wordsOnly ? undefined : node.shape?.type;
	const area = (type
		? evaluatePresetShape(type, shape.w, shape.h, presetAdjustments(type, node.shape?.adj))
				?.textRect
		: undefined) ?? { l: 0, t: 0, r: shape.w, b: shape.h };
	const counter = labelCounterTurn(shape.rotation, node.alg.params.autoTxRot);
	const long = Math.max(0, area.r - area.l);
	const short = Math.max(0, area.b - area.t);
	const sideways = Math.abs(counter / 90) % 2 === 1;
	const [w, h] = sideways ? [short, long] : [long, short];
	const placed = turnedAbout(
		{
			x: shape.x + (area.l + area.r - w) / 2,
			y: shape.y + (area.t + area.b - h) / 2,
			width: w,
			height: h,
		},
		{ x: shape.x, y: shape.y, width: shape.w, height: shape.h },
		shape.rotation,
	);
	const rotation = labelTurn(shape.rotation, counter);
	return {
		x: placed.x * PX_PER_PT,
		y: placed.y * PX_PER_PT,
		width: w * PX_PER_PT,
		height: h * PX_PER_PT,
		...(rotation ? { rotation } : {}),
	};
}
