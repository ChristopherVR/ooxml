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
import { wrapStyledRuns } from '../../text/wrap-styled-runs';

export type SvgTextMeasurer = (
	text: string,
	font: { family: string; size: number; bold: boolean; italic: boolean },
) => number;

export type SvgTextWidthOverride = (...args: Parameters<SvgTextMeasurer>) => number | undefined;

type SvgTextSegment = TextSegment & { paragraphIndex?: number };

/** Basic horizontal wrapping for static exports. Unknown fonts use fallback metrics. */
export function svgTextLines(
	segments: TextSegment[],
	width: number,
	fontSize: number,
	fontFamily: string,
	measure?: SvgTextMeasurer,
): SvgTextSegment[][] {
	let paragraphIndex = 0;
	let paragraphProperties: TextStyle | undefined;
	return wrapStyledRuns(
		segments.map((segment) => {
			const paragraphBreak = isParagraphSeparatorSegment(segment);
			if (paragraphBreak) {
				paragraphIndex++;
				paragraphProperties = undefined;
			} else if (segment.paragraphProperties) paragraphProperties = segment.paragraphProperties;
			return {
				...segment,
				text: paragraphBreak || segment.isLineBreak ? '\n' : segment.text,
				...(paragraphProperties && { paragraphProperties }),
				...(paragraphIndex && { paragraphIndex }),
			};
		}),
		width,
		(content, segment) => {
			const size = segment.style.fontSize ?? fontSize;
			const family = segment.style.fontFamily ?? fontFamily;
			// A symbol fallback stack (`svg-symbol-text.ts`) is measured in its first family.
			const table = FONT_ADVANCE_TABLES[family.split(',')[0]!] ?? DEFAULT_FONT_ADVANCE_TABLE;
			const measured = measure?.(content, {
				family,
				size,
				bold: !!segment.style.bold,
				italic: !!segment.style.italic,
			});
			return measured !== undefined && Number.isFinite(measured) && measured >= 0
				? measured
				: measureTextWidth(content, size, table);
		},
	);
}

interface SvgTextGeometry {
	boxHeight: number;
	defaultFontSize: number;
	defaultFontFamily?: string;
	bodyStyle: TextStyle | undefined;
	lineSpacingReduction?: number | undefined;
}

/** Positions the wrapped lines inside the DrawingML text body's vertical insets. */
export function svgTextBaselines(
	lines: readonly SvgTextSegment[][],
	geometry: SvgTextGeometry,
): number[] {
	const pitches = lineMetrics(lines, geometry);
	const { bodyStyle, boxHeight } = geometry;
	const textHeight = pitches.reduce((sum, { pitch, before }) => sum + pitch + before, 0);
	const top = bodyStyle?.bodyInsetTop ?? 0;
	const freeHeight = boxHeight - top - (bodyStyle?.bodyInsetBottom ?? 0) - textHeight;
	let y = top;
	if (bodyStyle?.vAlign === 'bottom') y += freeHeight;
	if (bodyStyle?.vAlign === 'middle') y += freeHeight / 2;
	return pitches.map(({ size, pitch, descent, before }) => {
		y += before;
		const baseline = y + powerPointBaseline(pitch, size, descent);
		y += pitch;
		return baseline;
	});
}

/** Fit a text body whose normal autofit has no saved font scale. */
export function fitSvgText(
	geometry: SvgTextGeometry,
	layout: (scale: number) => SvgTextSegment[][],
): number {
	const { boxHeight, bodyStyle, defaultFontSize } = geometry;
	const room = boxHeight - (bodyStyle?.bodyInsetTop ?? 0) - (bodyStyle?.bodyInsetBottom ?? 0);
	if (room <= 0) return 1;
	const fits = (scale: number) =>
		lineMetrics(layout(scale), {
			...geometry,
			defaultFontSize: defaultFontSize * scale,
		}).reduce((height, { pitch, before }) => height + pitch + before, 0) <= room;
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

function lineMetrics(lines: readonly SvgTextSegment[][], geometry: SvgTextGeometry) {
	const { bodyStyle, defaultFontFamily, defaultFontSize, lineSpacingReduction = 0 } = geometry;
	let paragraphIndex = 0;
	return lines.map((line) => {
		const size =
			line.reduce(
				(largest, { style }) => Math.max(largest, style.fontSize ?? defaultFontSize),
				0,
			) || defaultFontSize;
		const first = line[0];
		const paragraph = first?.style;
		const authored = first?.paragraphProperties;
		const before =
			first?.paragraphIndex !== undefined && first.paragraphIndex !== paragraphIndex
				? (first.paragraphProperties?.paragraphSpacingBefore ??
					paragraph?.paragraphSpacingBefore ??
					0)
				: 0;
		if (first?.paragraphIndex !== undefined) paragraphIndex = first.paragraphIndex;
		const paragraphRatio = authored?.lineSpacing ?? paragraph?.lineSpacing;
		const exactPoints =
			authored?.lineSpacingExactPt ??
			paragraph?.lineSpacingExactPt ??
			(paragraphRatio === undefined ? bodyStyle?.lineSpacingExactPt : undefined);
		const ratio = paragraphRatio ?? bodyStyle?.lineSpacing ?? 1;
		const reduced = Math.max(
			0.001,
			(Number.isFinite(ratio) && ratio > 0 ? ratio : 1) - lineSpacingReduction,
		);
		const pitch =
			exactPoints !== undefined && Number.isFinite(exactPoints) && exactPoints > 0
				? (Math.round(exactPoints) || exactPoints) * (96 / 72)
				: size * POWERPOINT_SINGLE_LINE_PITCH * reduced;
		const family =
			line.find(({ style }) => (style.fontSize ?? defaultFontSize) === size)?.style.fontFamily ??
			defaultFontFamily;
		const metrics = family ? officeFontVerticalMetrics(family) : undefined;
		return {
			size,
			before,
			pitch,
			descent: metrics ? powerPointDescent(size, metrics) : undefined,
		};
	});
}
