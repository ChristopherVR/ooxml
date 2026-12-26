// How a chart's text is turned (`a:bodyPr/@rot` and `@vert`, ECMA-376 Part 1, 21.1.2.1.1), shared by
// the chart painters: the authored angle of a title or of tick labels, letters stacked one below
// the other, and the box a turned text takes.
import { NS, first } from '../xml/index';
import { parseDrawingBodyProperties } from '../drawingml/read-text-body';
import type { ChartTextBody, ChartTitle } from './model-series';
import { parseChartFragment } from './xml-fragment';

export interface ChartTextOrientation {
	/** Clockwise degrees in (-180, 180]. */
	angle: number;
	/** Upright letters, one below the other (`wordArtVert`, `wordArtVertRtl`). */
	stacked?: 'ltr' | 'rtl';
}

/** The quarter turns of `vert`. East Asian and Mongolian vertical text turns as a whole here. */
const VERTICAL_ANGLES: Readonly<Record<string, number>> = {
	vert: 90,
	eaVert: 90,
	mongolianVert: 90,
	vert270: -90,
};

/**
 * The orientation `rot` (degrees) and `vert` ask for, or `undefined` when the text keeps its
 * automatic one: neither says anything, or `rot` is the -1000 degrees Office writes for automatic.
 */
export function chartTextOrientation(
	rotation: number | null | undefined,
	vertical: string | null | undefined,
): ChartTextOrientation | undefined {
	const authored =
		rotation !== null &&
		rotation !== undefined &&
		Number.isFinite(rotation) &&
		Math.abs(rotation) <= 360;
	const turn =
		vertical && Object.hasOwn(VERTICAL_ANGLES, vertical) ? VERTICAL_ANGLES[vertical] : undefined;
	const stacked =
		vertical === 'wordArtVert' ? 'ltr' : vertical === 'wordArtVertRtl' ? 'rtl' : undefined;
	if (!authored && turn === undefined && !stacked) return undefined;
	const raw = ((authored ? rotation : 0) + (turn ?? 0)) % 360;
	const angle = raw > 180 ? raw - 360 : raw <= -180 ? raw + 360 : raw;
	return { angle: angle || 0, ...(stacked ? { stacked } : {}) };
}

/** The orientation written on a chart text body (`c:rich`, `c:txPr`). */
export function chartBodyOrientation(
	body: ChartTextBody | undefined,
): ChartTextOrientation | undefined {
	const source = body?.sourceXml;
	// Most text bodies say nothing about direction; leave their XML unparsed.
	if (!source || !/\s(?:rot|vert)\s*=/u.test(source)) return undefined;
	const properties = parseDrawingBodyProperties(
		first(parseChartFragment('txPr', source), 'bodyPr', NS.a),
	);
	return chartTextOrientation(properties?.rotation, properties?.vertical);
}

/** A title's own rich text decides; a title linked to a cell is turned by its text properties. */
export function chartTitleOrientation(
	title: ChartTitle | undefined,
): ChartTextOrientation | undefined {
	return chartBodyOrientation(title?.tx?.rich) ?? chartBodyOrientation(title?.txPr);
}

/** The absolute cosine and sine of `angle` degrees, exact at quarter turns. */
export function chartTurnFactors(angle: number): { cos: number; sin: number } {
	const radians = (angle * Math.PI) / 180;
	const snap = (value: number): number => {
		const size = Math.abs(value);
		return size < 1e-9 ? 0 : size > 1 - 1e-9 ? 1 : size;
	};
	return { cos: snap(Math.cos(radians)), sin: snap(Math.sin(radians)) };
}

/** The upright box around a `width` by `height` box turned by `angle` degrees. */
export function turnedBoxSize(
	width: number,
	height: number,
	angle: number,
): { width: number; height: number } {
	const { cos, sin } = chartTurnFactors(angle);
	return { width: width * cos + height * sin, height: width * sin + height * cos };
}
