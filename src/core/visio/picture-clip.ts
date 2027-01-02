import type { PolylineBudget } from './polyline-budget';
import { geometryPaths } from './geometry';
import type { CurveWork } from './nurbs-flatten';
import { number, type Report, type Section, type Sheet } from './sheet';

/** Bounds on one clip path, on top of the document's own budget for geometry rows. */
export const VISIO_PICTURE_CLIP_LIMITS = Object.freeze({
	maxCommands: 10_000,
	maxCharacters: 500_000,
	/** Largest coordinate in inches. */
	maxCoordinate: 1e6,
});

/** The section a ClippingPath text names, one-based and with leading zeros allowed. */
const SECTION = /^geometry0*([1-9]\d{0,8})\.path$/i;
const TOKENS = /[a-z]|[^\sa-z]+/gi;

/** Whether the path stays within the limits. A curve letter counts as one command. */
function bounded(path: string): boolean {
	const limits = VISIO_PICTURE_CLIP_LIMITS;
	if (path.length > limits.maxCharacters) return false;
	let commands = 0;
	for (const [token] of path.matchAll(TOKENS)) {
		if (/^[a-z]$/i.test(token)) {
			if (++commands > limits.maxCommands) return false;
		} else if (!(Math.abs(Number(token)) <= limits.maxCoordinate)) return false;
	}
	return true;
}

/**
 * The outline a picture is cut to instead of its frame, as SVG path data in local y-up inches to
 * fill by the even-odd rule. Undefined keeps the frame.
 *
 * Measured in Visio 16 (`picture-clipping-native.md`): the ClippingPath cell holds the text
 * `Geometry1.Path`, which names a Geometry section of the same shape. NoShow and NoFill of that
 * section do not matter, corner rounding applies, an open path is closed and the picture may reach
 * beyond the frame. A reference formula (its value is 0), any other text, a section the shape does
 * not have and a section that draws nothing all leave the picture in its frame.
 *
 * An outline that would have to be guessed (an unusable cell, or rows that do not begin with a
 * start point) keeps the frame too, with a notice.
 */
export function visioPictureClip(
	sheet: Sheet,
	width: number,
	height: number,
	report: Report,
	consume: () => void,
	consumeWork: CurveWork,
	polylines?: PolylineBudget,
): string | undefined {
	const cell = sheet.cells.get('ClippingPath');
	// Longer texts cannot name a section; do not scan them.
	if (!cell?.value || cell.error !== undefined || cell.value.length > 64) return undefined;
	const named = SECTION.exec(cell.value)?.[1];
	if (named === undefined) return undefined;
	let source: Section | undefined;
	for (const section of sheet.sections.values())
		if (section.name === 'Geometry' && !section.deleted && Number(section.index) === +named - 1)
			source = section;
	if (!source || ![...source.rows.values()].some((row) => !row.deleted)) return undefined;
	// Only the rows count: without its own cells the section is shown, filled and outlined.
	const alone = { ...source, cells: new Map() };
	// The shape's own geometry already reports an unusable Rounding.
	const rounding = sheet.cells.get('Rounding');
	const cells = new Map(
		rounding && number(sheet.cells, 'Rounding', 0) > 0 ? [['Rounding', rounding]] : [],
	);
	let guessed = false;
	const path = geometryPaths(
		{ cells, sections: new Map([['clip', alone]]) },
		width,
		height,
		(code, message) => {
			if (code === 'missing-cached-value') guessed = true;
			else if (code === 'unsupported-corner-rounding') report(code, message);
		},
		consume,
		consumeWork,
		undefined,
		// The shape's own geometry counts it where it is left out.
		polylines && { ...polylines, omit: () => undefined },
	).find((geometry) => geometry.fill)?.path;
	if (path === undefined || guessed || !path.startsWith('M') || !bounded(path)) {
		report(
			'unsupported-image-clipping',
			'The outline this picture is clipped to is unsupported or too large; the shape frame is used.',
		);
		return undefined;
	}
	return /[^M\d\s.e+-]/i.test(path) ? path : undefined;
}
