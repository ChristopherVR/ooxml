import type { VisioFillGradient } from './model';
import { canUseVisioSigmaInterpolation } from './native-gradient-stops';
import { linearGradientEndpoints } from './theme-gradient';
import { radialFillGradient } from './radial-fill-gradient';
import { regionFillGradient } from './region-fill-gradient';
import { number, type Cells } from './sheet';
import { clampUnitInterval } from '../color/color-primitives';

/** Native cached classic gradients 25-40. */
export function legacyFillGradient(
	cells: Cells,
	width: number,
	height: number,
	resolve: (name: string) => string,
): VisioFillGradient | undefined {
	const pattern = number(cells, 'FillPattern', 1);
	if (
		pattern < 25 ||
		pattern > 40 ||
		!Number.isInteger(pattern) ||
		!Number.isFinite(width) ||
		width <= 0 ||
		!Number.isFinite(height) ||
		height <= 0 ||
		number(cells, 'FillGradientEnabled', 0) !== 0
	)
		return undefined;
	const foreground = resolve('FillForegnd'),
		background = resolve('FillBkgnd');
	if (!foreground || !background) return undefined;
	const front = {
		color: foreground,
		opacity: clampUnitInterval(1 - number(cells, 'FillForegndTrans', 0)),
	};
	const back = {
		color: background,
		opacity: clampUnitInterval(1 - number(cells, 'FillBkgndTrans', 0)),
	};
	const stops = [
		{ offset: 0, ...front },
		{ offset: 1, ...back },
	];
	// Visio paints opaque colors as those of a saved gradient, but for the round ones and the mirrored
	// 26 and 29. Its SVG export has plain ones, and larger circles, for all of them.
	const blend = <T extends VisioFillGradient>(gradient: T): T =>
		canUseVisioSigmaInterpolation(gradient)
			? { ...gradient, interpolation: 'sigma-gamma22' }
			: gradient;
	if (pattern >= 31 && pattern <= 35)
		return blend(regionFillGradient([12, 11, 9, 8, 10][pattern - 31]!, stops)!);
	if (pattern >= 36)
		// The background color is reached at the far sides, for 40 at all four.
		return {
			...radialFillGradient([7, 6, 2, 1, 3][pattern - 36]!, stops)!,
			radius: pattern === 40 ? 0.5 : 1,
		};
	const angle = pattern <= 26 ? 0 : pattern === 27 ? 180 : pattern <= 29 ? 90 : 270;
	const ends = linearGradientEndpoints(width, height, angle * 60_000);
	if (pattern === 26 || pattern === 29)
		return {
			type: 'linear',
			...ends,
			stops: [
				{ offset: 0, ...back },
				{ offset: 0.5, ...front },
				{ offset: 1, ...back },
			],
		};
	return blend({ type: 'linear', ...ends, stops });
}
