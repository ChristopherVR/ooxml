/**
 * Presentation-mode ink-annotation overlay helpers (pen / highlighter /
 * eraser / laser).
 *
 * React, Vue and Angular each carried a byte-identical `buildPathD`/
 * `getCursorForTool` pair (Angular's copy, already framework-free in
 * `presentation-annotations-helpers.ts`, additionally names them
 * `buildStrokePathD`/`cursorForTool` - the names this module keeps). This is
 * the one copy of the two pure functions; each binding's own annotation
 * overlay/composable/service can import them instead of redefining them.
 *
 * @module render/annotation-overlay
 */

/** A single {x, y} coordinate in slide-space pixels. */
export interface AnnotationOverlayPoint {
	x: number;
	y: number;
}

/** The tool currently armed in the presentation annotation overlay. */
export type AnnotationOverlayTool = 'none' | 'pen' | 'highlighter' | 'eraser' | 'laser';

/**
 * Build the SVG path `d` attribute for a polyline of stroke points, using
 * `M`/`L` commands (no bezier smoothing). Returns an empty string for an
 * empty point array.
 *
 * @example
 * buildStrokePathD([{x:0,y:0},{x:10,y:5}]) // "M 0 0 L 10 5"
 */
export function buildStrokePathD(points: readonly AnnotationOverlayPoint[]): string {
	if (points.length === 0) {
		return '';
	}
	const first = points[0]!;
	let d = `M ${first.x} ${first.y}`;
	for (let i = 1; i < points.length; i++) {
		const pt = points[i]!;
		d += ` L ${pt.x} ${pt.y}`;
	}
	return d;
}

/** Return the CSS `cursor` value that matches the armed annotation `tool`. */
export function cursorForTool(tool: AnnotationOverlayTool): string {
	switch (tool) {
		case 'laser':
			return 'none';
		case 'pen':
		case 'highlighter':
		case 'eraser':
			return 'crosshair';
		default:
			return 'default';
	}
}

/**
 * Diameter of the slide-show laser pointer dot, in CSS pixels. It is a fixed
 * screen size, as in PowerPoint: it does not grow with the slide's zoom and is
 * never stretched to the slide's aspect ratio (issue #1137, where it was a
 * circle in a stretched `viewBox="0 0 100 100"` and covered a fifth of the
 * slide as an oval).
 */
export const LASER_POINTER_DOT_SIZE_PX = 16;

/** Fill of the laser pointer dot. */
export const LASER_POINTER_COLOR = '#ef4444';

/** Soft glow around the laser pointer dot, also in fixed pixels. */
export const LASER_POINTER_GLOW = '0 0 8px 3px rgba(239, 68, 68, 0.6)';

/**
 * How the laser position passed to {@link laserPointerDotStyle} is measured:
 * `fraction` is 0..1 of the box the dot is placed in (the audience mirror and
 * normalised ink coordinates), `px` is CSS pixels from that box's top-left.
 */
export type LaserPointerUnit = 'fraction' | 'px';

/**
 * Inline style of the laser pointer dot. Every binding maps it onto one
 * absolutely positioned element OUTSIDE any stretched SVG, so the dot stays
 * round and {@link LASER_POINTER_DOT_SIZE_PX} wide whatever the slide size.
 * Keys are camelCase CSS properties (React `style`, Vue `:style`, Angular
 * `ngStyle`, `Object.assign(el.style)`); Svelte serialises it. Stacking
 * (`zIndex`) stays with the binding, which knows its overlay's layers. A
 * type alias, not an interface, so it is assignable to `CssStyleMap`.
 */
export type LaserPointerDotStyle = {
	readonly position: 'absolute';
	readonly left: string;
	readonly top: string;
	readonly width: string;
	readonly height: string;
	readonly marginLeft: string;
	readonly marginTop: string;
	readonly borderRadius: '50%';
	readonly background: string;
	readonly boxShadow: string;
	readonly pointerEvents: 'none';
};

/** Build the laser dot's inline style, centred on `point`. */
export function laserPointerDotStyle(
	point: AnnotationOverlayPoint,
	unit: LaserPointerUnit = 'fraction',
): LaserPointerDotStyle {
	const size = `${LASER_POINTER_DOT_SIZE_PX}px`;
	const offset = `${-LASER_POINTER_DOT_SIZE_PX / 2}px`;
	const at = (value: number): string => (unit === 'px' ? `${value}px` : `${value * 100}%`);
	return {
		position: 'absolute',
		left: at(point.x),
		top: at(point.y),
		width: size,
		height: size,
		marginLeft: offset,
		marginTop: offset,
		borderRadius: '50%',
		background: LASER_POINTER_COLOR,
		boxShadow: LASER_POINTER_GLOW,
		pointerEvents: 'none',
	};
}
