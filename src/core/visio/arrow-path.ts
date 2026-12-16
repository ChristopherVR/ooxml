import {
	openPathChord,
	openPathCircleCrossing,
	openPathPieces,
	openPathTrimmed,
	type OpenPathLocation,
	type OpenPathPiece,
} from '../geometry/open-path';
import {
	layoutVisioFilledArrowLine,
	type VisioArrowLineLayout,
	type VisioFilledArrow,
} from './filled-arrow';
import type { VisioGeometryEnd } from './model';

type Xy = readonly [number, number];

/**
 * Stem and marker anchors for set-back arrowheads on any open path: straight, routed (several
 * straight rows) or curved. Rules read from Visio 16 SVG exports and page renders (2026-12-17,
 * `scripts/office/visio/record-visio-arrow-paths.ps1`):
 *
 * - A straight end row (LineTo) is cut back along its own segment by the setback; when the
 *   segment is shorter than the setback the end keeps its full length and the glyph tip sits on
 *   it with no setback.
 * - A curved end row (ArcTo, EllipticalArcTo, NURBSTo, splines) is cut where it crosses the
 *   circle of the setback around the end, then a short straight stem runs toward the end, so the
 *   glyph lies on the chord from the cut to the end.
 * - A PolylineTo end row is never cut and its glyph sits on the end.
 * - Line caps (round, square, flat) do not change any of these setbacks.
 *
 * Returns `undefined` when the path is closed or malformed, or when the setbacks overlap.
 */
export function layoutVisioArrowPath(
	path: string,
	start: VisioFilledArrow | undefined,
	end: VisioFilledArrow | undefined,
	ends?: readonly [VisioGeometryEnd, VisioGeometryEnd],
): VisioArrowLineLayout | undefined {
	if (!start && !end) return undefined;
	for (const arrow of [start, end])
		if (
			arrow &&
			(!Number.isFinite(arrow.setback) ||
				!Number.isFinite(arrow.beginSetback) ||
				arrow.setback < 0 ||
				arrow.beginSetback < 0 ||
				arrow.beginSetback > arrow.setback)
		)
			return undefined;
	const pieces = openPathPieces(path);
	if (!pieces) return undefined;
	const first = pieces[0]!,
		last = pieces[pieces.length - 1]!;
	const kind = (side: 0 | 1, piece: OpenPathPiece): VisioGeometryEnd =>
		ends?.[side] ?? (piece.controls ? 'curve' : 'line');
	const startKind = kind(0, first),
		endKind = kind(1, last);
	// The measured straight-line layout keeps its native short-line cases.
	if (pieces.length === 1 && startKind === 'line' && endKind === 'line' && !first.controls)
		return layoutVisioFilledArrowLine(path, start, end);
	const startCut = cut(pieces, 'start', startKind, start);
	const endCut = cut(pieces, 'end', endKind, end);
	if (
		startCut &&
		endCut &&
		(startCut.at.piece > endCut.at.piece ||
			(startCut.at.piece === endCut.at.piece && startCut.at.t >= endCut.at.t))
	)
		return undefined;
	// Commands the cuts do not touch are copied unchanged (a line jump's arc stays an arc).
	let data = openPathTrimmed(path, pieces, startCut?.at, endCut?.at);
	if (startCut) {
		// A short stem from the marker anchor to the cut: the glyph's axis and the line's start.
		const head = `M ${pair(startCut.anchor)} L ${pair(startCut.at.point)}`;
		data = `${head} ${data.replace(/^M \S+ \S+ /, '')}`;
	}
	if (endCut && endCut.anchor !== endCut.at.point) data += ` L ${pair(endCut.anchor)}`;
	return {
		path: data,
		startSetback: startCut ? startCut.setback : 0,
		endSetback: endCut ? endCut.setback : 0,
	};
}

interface Cut {
	at: OpenPathLocation;
	/** Where the path now ends and the marker is anchored. */
	anchor: Xy;
	/** Distance from the anchor to the glyph tip (the marker's reference offset). */
	setback: number;
}

function cut(
	pieces: readonly OpenPathPiece[],
	side: 'start' | 'end',
	kind: VisioGeometryEnd,
	arrow: VisioFilledArrow | undefined,
): Cut | undefined {
	if (!arrow || kind === 'polyline' || arrow.setback === 0) return undefined;
	const piece = side === 'start' ? pieces[0]! : pieces[pieces.length - 1]!;
	const tip = side === 'start' ? piece.from : piece.to;
	// A straight end row is cut along its own segment only.
	if (kind === 'line' && !piece.controls && openPathChord(piece) <= arrow.setback) return undefined;
	const at = openPathCircleCrossing(pieces, side, arrow.setback, kind === 'line' ? 1 : Infinity);
	if (at === 'inside') return undefined;
	// The end of a straight row stops at the setback; every other cut keeps a stem toward the tip.
	if (side === 'end' && kind === 'line') return { at, anchor: at.point, setback: arrow.setback };
	const dx = at.point[0] - tip[0],
		dy = at.point[1] - tip[1];
	const length = Math.hypot(dx, dy) || 1;
	const anchor: Xy = [
		tip[0] + (dx / length) * arrow.beginSetback,
		tip[1] + (dy / length) * arrow.beginSetback,
	];
	return { at, anchor, setback: arrow.beginSetback };
}

const text = (n: number) => {
	const rounded = Math.round(n * 1e9) / 1e9;
	return String(rounded === 0 ? 0 : rounded);
};
const pair = ([x, y]: Xy) => `${text(x)} ${text(y)}`;
