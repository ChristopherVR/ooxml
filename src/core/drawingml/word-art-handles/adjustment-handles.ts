/**
 * The adjustments of a WordArt transform as draggable handles: which guides a preset takes, their
 * limits and defaults (from the transcribed preset definitions), where a handle sits in the box
 * for a value, and the value under a dragged point. A vertical adjustment is a fraction of the
 * box's height and is dragged on the left edge, a horizontal one a fraction of its width; an
 * angle runs round the box's ellipse and a radius scales it. The guides decide what a value means;
 * the places of the handles are this editor's own, not measured in Office. DOM-free.
 */
import type { DrawingTextWarp } from '../text-model';
import { readWarpAdjustments } from '../warp-adjustments';
import { WARP_PRESET_DEFINITIONS } from '../text-warp/preset-definitions';

export type WarpHandleAxis = 'x' | 'y' | 'shift' | 'angle' | 'radius';

export interface WarpAdjustment {
	/** The guide the file stores (`adj`, or `adj1` and `adj2` of a preset with two). */
	name: 'adj' | 'adj1' | 'adj2';
	axis: WarpHandleAxis;
	min: number;
	max: number;
	default: number;
}

const FULL_TURN = 21600000;
const HORIZONTAL = new Set(['textPlain', 'textFadeUp', 'textFadeDown']);
const ANGLE_DEFAULTS: Readonly<Record<string, number>> = {
	textArchUp: 10800000,
	textArchDown: 0,
	textCircle: 10800000,
	textButton: 10800000,
};
/**
 * The inner ellipse of the pour presets, as a share of the box's. The arches' start angle has no
 * handle: the envelope draws them at their default angle.
 */
const POUR_DEFAULTS: Readonly<Record<string, number>> = {
	textArchUpPour: 50000,
	textArchDownPour: 25000,
	textCirclePour: 50000,
	textButtonPour: 50000,
};
const MAX_POUR_RADIUS = 99000;

const angle = (name: WarpAdjustment['name'], value: number): WarpAdjustment => ({
	name,
	axis: 'angle',
	min: 0,
	max: FULL_TURN - 1,
	default: value,
});

/** The adjustments `preset` takes, first to last; none for an unknown preset or no transform. */
export function warpPresetAdjustments(preset: string): readonly WarpAdjustment[] {
	const turned = Object.hasOwn(ANGLE_DEFAULTS, preset) ? ANGLE_DEFAULTS[preset] : undefined;
	if (turned !== undefined) return [angle('adj', turned)];
	const pour = Object.hasOwn(POUR_DEFAULTS, preset) ? POUR_DEFAULTS[preset] : undefined;
	if (pour !== undefined) {
		const radius: WarpAdjustment = {
			name: 'adj2',
			axis: 'radius',
			min: 0,
			max: MAX_POUR_RADIUS,
			default: pour,
		};
		return preset === 'textCirclePour' ? [angle('adj1', 10800000), radius] : [radius];
	}
	if (preset === 'textRingInside' || preset === 'textRingOutside')
		return [{ name: 'adj', axis: 'y', min: 50000, max: 99000, default: 60000 }];
	const definition = Object.hasOwn(WARP_PRESET_DEFINITIONS, preset)
		? WARP_PRESET_DEFINITIONS[preset]
		: undefined;
	if (!definition) return [];
	const range = (guide: string): [number, number] | undefined => {
		for (const { formula } of definition.gdLst) {
			const [operator, min, name, max] = formula.split(/\s+/);
			if (operator === 'pin' && name === guide) return [Number(min), Number(max)];
		}
		return undefined;
	};
	const main = range('adj');
	const second = range('adj2');
	const result: WarpAdjustment[] = [];
	if (main)
		result.push({
			name: second ? 'adj1' : 'adj',
			axis: HORIZONTAL.has(preset) ? 'x' : 'y',
			min: main[0],
			max: main[1],
			default: definition.defaultAdj,
		});
	if (second)
		result.push({
			name: 'adj2',
			axis: 'shift',
			min: second[0],
			max: second[1],
			default: definition.defaultAdj2 ?? 0,
		});
	return result;
}

const clamp = (item: WarpAdjustment, value: number): number =>
	Math.max(item.min, Math.min(item.max, Math.round(value)));

/** The value `warp` has for each of its preset's adjustments, defaults filled in. */
export function warpAdjustmentValues(warp: DrawingTextWarp): number[] {
	const written = readWarpAdjustments(warp);
	return warpPresetAdjustments(warp.preset).map((item) =>
		clamp(item, (item.name === 'adj2' ? written[1] : written[0]) ?? item.default),
	);
}

/** `warp` with one adjustment changed. Guides it does not name stay as they are. */
export function withWarpAdjustment(
	warp: DrawingTextWarp,
	item: WarpAdjustment,
	value: number,
): DrawingTextWarp {
	const formula = `val ${clamp(item, value)}`;
	const names: readonly string[] = item.name === 'adj2' ? ['adj2'] : ['adj', 'adj1'];
	const guides = (warp.guides ?? []).map((guide) => ({ ...guide }));
	const existing = guides.find((guide) => names.includes(guide.name));
	if (existing) existing.formula = formula;
	else if (item.name === 'adj2') guides.push({ name: item.name, formula });
	else guides.unshift({ name: item.name, formula });
	return { ...warp, guides };
}

export interface WarpHandlePoint {
	x: number;
	y: number;
}

/** Where the handle of adjustment `index` sits in a `width` x `height` box. */
export function warpHandlePoint(
	warp: DrawingTextWarp,
	index: number,
	width: number,
	height: number,
): WarpHandlePoint | undefined {
	const items = warpPresetAdjustments(warp.preset);
	const item = items[index];
	const values = warpAdjustmentValues(warp);
	const value = values[index];
	if (!item || value === undefined) return undefined;
	const share = value / 100000;
	if (item.axis === 'y') return { x: 0, y: share * height };
	if (item.axis === 'x') return { x: share * width, y: warp.preset === 'textFadeUp' ? 0 : height };
	if (item.axis === 'shift') return { x: (0.5 + share) * width, y: height };
	const start =
		items.length > 1 ? (values[0] ?? 0) : warp.preset === 'textArchDownPour' ? 0 : FULL_TURN / 2;
	const turn = ((item.axis === 'angle' ? value : start) / (FULL_TURN / 2)) * Math.PI;
	const scale = item.axis === 'angle' ? 1 : share;
	return {
		x: (width / 2) * (1 + scale * Math.cos(turn)),
		y: (height / 2) * (1 + scale * Math.sin(turn)),
	};
}

/** The value of `item` with its handle dragged to a point of the box. */
export function warpValueAt(
	item: WarpAdjustment,
	point: WarpHandlePoint,
	width: number,
	height: number,
): number {
	if (!(width > 0) || !(height > 0)) return item.default;
	const u = point.x / (width / 2) - 1;
	const v = point.y / (height / 2) - 1;
	if (item.axis === 'angle') {
		if (u === 0 && v === 0) return item.default;
		const turn = Math.round((Math.atan2(v, u) / Math.PI) * (FULL_TURN / 2));
		return clamp(item, (turn + FULL_TURN) % FULL_TURN);
	}
	if (item.axis === 'radius') return clamp(item, Math.hypot(u, v) * 100000);
	if (item.axis === 'y') return clamp(item, (point.y / height) * 100000);
	return clamp(item, (point.x / width - (item.axis === 'shift' ? 0.5 : 0)) * 100000);
}
