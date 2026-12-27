/**
 * The numbers of the SVG filter that lights a bevel, DOM-free.
 *
 * The geometry's alpha is blurred (the blur reads as a smooth distance to the edge), a transfer
 * table from `bevelHeightTable` turns that distance into the bevel type's profile height, and a
 * diffuse lighting filter lights it with the directional light fitted to the shape's
 * `BevelLightingType` (`bevelLight`). Only the departure from the unlit fill is kept: black where
 * the surface is darker, white where it is brighter, scaled by the material. The powder materials
 * add a white lift.
 *
 * The filter runs on a group that undoes the shape's whole transform and then turns it by 90
 * degrees, so its axes are the page's and its unit is a CSS pixel. Chromium takes the light's height
 * through the transform as the mean of the x and y scales, so under a flip (the page's, or that of a
 * reflection, which shows the bevel again) it became 0 and every face went black. Under a turn it
 * paints the filter upright first. It also multiplies the surface scale by the unit, which made an
 * inch-based slope 96 times too steep. The light is turned here instead: Visio's light turns and flips
 * with the shape.
 */
import {
	BEVEL_BLUR_WIDTHS,
	bevelHeightTable,
	bevelLight,
	bevelMaterial,
} from '../drawingml/bevel-shading';
import type { VisioMatrix, VisioShape } from './model';

/** The filter's own unit: a CSS pixel at 100% zoom. */
const PIXELS_PER_INCH = 96;

export interface VisioBevelFilter {
	/** The shape's coordinates in page pixels turned by 90 degrees, without the translation; and its inverse. */
	matrix: readonly [number, number, number, number];
	inverse: readonly [number, number, number, number];
	/** The filter region in the same coordinates. */
	region: { x: number; y: number; width: number; height: number };
	/** Opacity of the white the powder materials add. */
	lift: number;
	shading?: {
		blur: number;
		/** Heights over the blurred alpha. */
		table: number[];
		surfaceScale: number;
		/** The light's direction in degrees. */
		azimuth: number;
		elevation: number;
		/** Blur of the lit surface that hides the 256 steps of a wide bevel; 0 is none. */
		smooth: number;
		/** Black and white overlay: opacity = `k` * the lit grey + `k0`. */
		shade: { k: number; k0: number };
		highlight: { k: number; k0: number };
	};
}
/**
 * The filter of a shape placed by `placed` (inches), whose drawing fills `box` in its own units.
 * `lit` is where the shape's own axes point where `placed` does not say: a solid's outline is
 * already projected, so its turn is not in `placed`.
 */
export function bevelFilter(
	shape: VisioShape,
	placed: VisioMatrix,
	box: VisioBevelFilter['region'],
	lit: VisioMatrix = placed,
): VisioBevelFilter | undefined {
	const bevel = shape.style.bevel;
	// A bevel with no size only makes the shape solid for the extrusion and contour.
	if (!bevel || bevel.width <= 0 || bevel.height <= 0) return undefined;
	const { contrast, lift } = bevelMaterial(bevel.material ?? 0);
	if (contrast <= 0 && lift <= 0) return undefined;
	const px = PIXELS_PER_INCH;
	// (x, y) on the page is (-y, x) here.
	const [a, b, c, d] = [placed[1] * px, placed[0] * px, placed[3] * px, placed[2] * px];
	const det = a * d - b * c;
	if (!Number.isFinite(1 / det)) return undefined;
	const width = bevel.width * px;
	const corners = [box.x, box.x + box.width].flatMap((x) =>
		[box.y, box.y + box.height].map((y) => [a * x + c * y, b * x + d * y] as const),
	);
	const [xs, ys] = [corners.map(([x]) => x), corners.map(([, y]) => y)];
	const [x, y] = [Math.min(...xs) - width, Math.min(...ys) - width];
	const result: VisioBevelFilter = {
		matrix: [a, b, c, d],
		inverse: [d / det, -b / det, -c / det, a / det],
		region: { x, y, width: Math.max(...xs) + width - x, height: Math.max(...ys) + width - y },
		lift,
	};
	if (contrast <= 0) return result;
	const side = Math.min(
		Math.abs(box.width) * Math.hypot(a, b),
		Math.abs(box.height) * Math.hypot(c, d),
	);
	// Bevels from two sides meet in the middle, where Visio cuts their profile off.
	const reach = Math.min(1, side / 2 / width);
	const table = bevelHeightTable(bevel.type, undefined, reach);
	const light = bevelLight(bevel.lighting ?? 0);
	// A light fitted from below the page is its opposite from above, taking brightness away.
	const sign = light.elevation < 0 ? -1 : 1;
	// The fitted azimuth is for an upright shape (y down); the shape's transform turns it.
	const azimuth = (light.azimuth * Math.PI) / 180 + (bevel.lightingAngle ?? 0);
	const [lx, ly] = [sign * Math.cos(azimuth), -sign * Math.sin(azimuth)];
	const smooth = (width * reach) / 16;
	// Brightness against the unlit fill is r = ambient + diffuse * R, R the lit grey. Shades (r < 1)
	// are black at contrast * (1 - r), highlights (r > 1) white at 0.6 contrast * (r - 1).
	const slope = sign * light.diffuse * contrast;
	result.shading = {
		blur: width * reach * BEVEL_BLUR_WIDTHS,
		table: table.values,
		// SVG's Sobel factors double the slope they are given, so halve it.
		surfaceScale: Math.min(60, (table.rise * bevel.height * px) / 2),
		azimuth: (Math.atan2(lit[0] * lx + lit[2] * ly, lit[1] * lx + lit[3] * ly) * 180) / Math.PI,
		elevation: Math.abs(light.elevation),
		smooth: smooth > 0.6 ? Math.min(4, smooth) : 0,
		shade: { k: -slope, k0: contrast * (1 - light.ambient) },
		highlight: { k: 0.6 * slope, k0: 0.6 * contrast * (light.ambient - 1) },
	};
	return result;
}
