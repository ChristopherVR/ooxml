/**
 * Pure connector line-style helpers shared across bindings.
 *
 * Compound (double/triple) parallel-stroke geometry and connector-family
 * classification. No framework imports. The actual SVG `<marker>` / `<path>`
 * emission stays in each binding's view layer.
 */

import { screenBorderWidth, screenStrokeWidth } from './device-pixel-stroke';

export {
	getCompoundLineOffsets,
	getCompoundLineWidths,
	type CompoundLineType,
} from 'ooxml-core/drawingml';

/**
 * The on-screen CSS width of connector strand `idx`. A single line keeps its
 * REAL width, however thin ({@link getCompoundLineWidths} floors it at one slide
 * pixel for the numeric attribute, and that floor would round a 0.25 pt line up
 * to two device pixels where PowerPoint paints one), snapped to whole device
 * pixels inside a stage (see `screenStrokeWidth`) and still at least one slide
 * pixel anywhere a stage is not publishing a device pixel (exports), where a
 * connector has always been floored at 1px.
 */
export function connectorStrandScreenWidth(
	widths: readonly number[],
	strokeWidth: number,
	idx: number,
): string {
	// Compound strands keep their fractions of the line (PowerPoint paints them
	// unrounded, filling exactly the line's width), so only a single strand snaps.
	return widths.length > 1
		? screenBorderWidth(widths[idx] ?? strokeWidth)
		: screenStrokeWidth(strokeWidth, 1);
}

/**
 * Map an OOXML line-cap token (`a:ln/@cap`) to its SVG `stroke-linecap` value.
 *
 * `flat` -> `butt`, `sq` -> `square`, `rnd` -> `round`. Anything absent or
 * unrecognised falls back to `butt`: PowerPoint draws a flat cap when a line
 * declares no `cap` and no theme line style supplies one (measured on a 12 pt line:
 * it ends exactly at its endpoints, where `rnd` and `sq` overshoot by half the width).
 */
export function svgLineCap(
	lineCap: 'flat' | 'rnd' | 'sq' | undefined,
	dashed = false,
): 'butt' | 'round' | 'square' {
	switch (lineCap) {
		case 'flat':
			return 'butt';
		case 'sq':
			// PowerPoint leaves interior dashes flat; only the line's own ends overshoot.
			return dashed ? 'butt' : 'square';
		case 'rnd':
			return 'round';
		default:
			return 'butt';
	}
}

/** Connector routing family, derived from the OOXML preset shape type. */
export type ConnectorKind = 'straight' | 'bent' | 'curved';

/**
 * Classify a connector by its OOXML preset shape type (case-insensitive):
 * `bentConnector*` → `"bent"`, `curvedConnector*` → `"curved"`, everything
 * else (incl. `straightConnector1`) → `"straight"`.
 */
export function connectorKind(shapeType: string | undefined): ConnectorKind {
	const t = (shapeType ?? '').toLowerCase();
	if (t.includes('bentconnector')) {
		return 'bent';
	}
	if (t.includes('curvedconnector')) {
		return 'curved';
	}
	return 'straight';
}

/**
 * Determine whether a connector `shapeType` requires multi-segment (path)
 * rendering rather than a simple `<line>` element.
 */
export function connectorNeedsPath(shapeType: string | undefined): boolean {
	return connectorKind(shapeType) !== 'straight';
}
