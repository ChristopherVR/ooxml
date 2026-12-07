import type { TextSegment, TextStyle } from '../core/types/text';
import { isParagraphSeparatorSegment } from '../core/utils/text-segment-paragraph-break';
import {
	POWERPOINT_SINGLE_LINE_PITCH,
	powerPointBaseline,
	powerPointDescent,
} from '../core/utils/powerpoint-baseline';
import { officeFontVerticalMetrics } from '../../text/font-metrics/vertical-metrics';
import {
	DEFAULT_FONT_ADVANCE_TABLE,
	FONT_ADVANCE_TABLES,
} from '../../text/font-metrics/font-advance-widths.generated';
import { measureTextWidth } from '../../diagram/layout/smartart-text-wrap-fit';
import { wrapStyledRuns, type WrapStyledRunsOptions } from '../../text/wrap-styled-runs';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';

const PIXELS_PER_POINT = EMU_PER_POINT / EMU_PER_PIXEL;

export type SvgTextMeasurer = (
	text: string,
	font: { family: string; size: number; bold: boolean; italic: boolean },
) => number;

export type SvgTextWidthOverride = (...args: Parameters<SvgTextMeasurer>) => number | undefined;

/** Convert the run's spacing from hundredths of a point to slide pixels. */
export function svgCharacterSpacing(style: TextStyle): number {
	const spacing = style.characterSpacing ?? 0;
	return Number.isFinite(spacing) ? (spacing / 100) * PIXELS_PER_POINT : 0;
}

export function measureSvgTextRun(
	content: string,
	segment: TextSegment,
	fontSize: number,
	fontFamily: string,
	measure?: SvgTextMeasurer,
): number {
	const size = segment.style.fontSize ?? fontSize;
	const family = segment.style.fontFamily ?? fontFamily;
	const measured = measure?.(content, {
		family,
		size,
		bold: !!segment.style.bold,
		italic: !!segment.style.italic,
	});
	// Own entries only, so a font named `constructor` measures like any unknown font.
	const first = family.split(',')[0]!;
	const table =
		(Object.hasOwn(FONT_ADVANCE_TABLES, first) ? FONT_ADVANCE_TABLES[first] : undefined) ??
		DEFAULT_FONT_ADVANCE_TABLE;
	const advance =
		measured !== undefined && Number.isFinite(measured) && measured >= 0
			? measured
			: measureTextWidth(content, size, table);
	return Math.max(0, advance + svgCharacterSpacing(segment.style) * [...content].length);
}

/** Basic horizontal wrapping for static exports. Unknown fonts use fallback metrics. */
export function svgTextLines(
	segments: TextSegment[],
	width: number,
	fontSize: number,
	fontFamily: string,
	measure?: SvgTextMeasurer,
	options?: WrapStyledRunsOptions,
): TextSegment[][] {
	return wrapStyledRuns(
		segments.map((segment) => ({
			...segment,
			text: isParagraphSeparatorSegment(segment) || segment.isLineBreak ? '\n' : segment.text,
		})),
		width,
		(content, segment) => measureSvgTextRun(content, segment, fontSize, fontFamily, measure),
		options,
	);
}

export interface SvgTextLineSpacing {
	paragraph: TextStyle | undefined;
	spaceBefore: number;
	spaceAfter: number;
	/** The paragraph mark gives a blank line its font size. */
	emptyLineSize?: number | undefined;
}

type SvgLine = TextSegment[] | { runs: TextSegment[]; spacing: SvgTextLineSpacing };

interface SvgTextGeometry {
	boxHeight: number;
	defaultFontSize: number;
	defaultFontFamily?: string;
	bodyStyle: TextStyle | undefined;
	/** Normal autofit's line spacing reduction, subtracted from each proportional ratio. */
	lineSpacingReduction?: number | undefined;
}

/** Positions the wrapped lines inside the DrawingML text body's vertical insets. */
export function svgTextBaselines(lines: readonly SvgLine[], geometry: SvgTextGeometry): number[] {
	const pitches = lineMetrics(lines, geometry);
	const { bodyStyle, boxHeight } = geometry;
	const textHeight = pitches.reduce((sum, { height }) => sum + height, 0);
	const top = bodyStyle?.bodyInsetTop ?? 0;
	const freeHeight = boxHeight - top - (bodyStyle?.bodyInsetBottom ?? 0) - textHeight;
	let y = top;
	if (bodyStyle?.vAlign === 'bottom') y += freeHeight;
	if (bodyStyle?.vAlign === 'middle') y += freeHeight / 2;
	return pitches.map(({ size, pitch, descent, height, spaceBefore }) => {
		const baseline = y + spaceBefore + powerPointBaseline(pitch, size, descent);
		y += height;
		return baseline;
	});
}

/** Fit a text body whose normal autofit has no saved font scale. */
export function fitSvgText(
	geometry: SvgTextGeometry,
	layout: (scale: number) => SvgLine[],
): number {
	const { boxHeight, bodyStyle, defaultFontSize } = geometry;
	const room = boxHeight - (bodyStyle?.bodyInsetTop ?? 0) - (bodyStyle?.bodyInsetBottom ?? 0);
	if (room <= 0) return 1;
	const fits = (scale: number) =>
		lineMetrics(layout(scale), {
			...geometry,
			defaultFontSize: defaultFontSize * scale,
		}).reduce((height, line) => height + line.height, 0) <= room;
	if (fits(1)) return 1;
	let minimum = 0.1;
	let maximum = 1;
	for (let step = 0; step < 10; step++) {
		const next = (minimum + maximum) / 2;
		if (fits(next)) minimum = next;
		else maximum = next;
	}
	return minimum;
}

function lineMetrics(lines: readonly SvgLine[], geometry: SvgTextGeometry) {
	const { bodyStyle, defaultFontFamily, defaultFontSize, lineSpacingReduction = 0 } = geometry;
	return lines.map((entry) => {
		const runs = Array.isArray(entry) ? entry : entry.runs;
		const spacing = Array.isArray(entry) ? undefined : entry.spacing;
		const size =
			runs.reduce(
				(largest, { style }) => Math.max(largest, style.fontSize ?? defaultFontSize),
				0,
			) ||
			spacing?.emptyLineSize ||
			defaultFontSize;
		const paragraph = spacing ? spacing.paragraph : runs[0]?.style;
		const fallback = spacing ? undefined : bodyStyle;
		const exactPoints =
			paragraph?.lineSpacingExactPt ??
			(paragraph?.lineSpacing === undefined ? fallback?.lineSpacingExactPt : undefined);
		const ratio = paragraph?.lineSpacing ?? fallback?.lineSpacing ?? 1;
		const pitch =
			exactPoints !== undefined && Number.isFinite(exactPoints) && exactPoints > 0
				? (Math.round(exactPoints) || exactPoints) * PIXELS_PER_POINT
				: size *
					POWERPOINT_SINGLE_LINE_PITCH *
					Math.max(0.001, (Number.isFinite(ratio) && ratio > 0 ? ratio : 1) - lineSpacingReduction);
		const family =
			runs.find(({ style }) => (style.fontSize ?? defaultFontSize) === size)?.style.fontFamily ??
			defaultFontFamily;
		const metrics = family ? officeFontVerticalMetrics(family) : undefined;
		const spaceBefore = spacing?.spaceBefore ?? 0;
		return {
			size,
			pitch,
			spaceBefore,
			height: spaceBefore + pitch + (spacing?.spaceAfter ?? 0),
			descent: metrics ? powerPointDescent(size, metrics) : undefined,
		};
	});
}
