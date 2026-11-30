import type { TextSegment, TextStyle } from '../core/types/text';
import {
	POWERPOINT_SINGLE_LINE_PITCH,
	powerPointBaseline,
} from '../core/utils/powerpoint-baseline';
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

/** Basic horizontal wrapping for static exports. Unknown fonts use fallback metrics. */
export function svgTextLines(
	segments: TextSegment[],
	width: number,
	fontSize: number,
	fontFamily: string,
	measure?: SvgTextMeasurer,
): TextSegment[][] {
	return wrapStyledRuns(
		segments.map((segment) => ({
			...segment,
			text: segment.isParagraphBreak ? '\n' : segment.text,
		})),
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
	bodyStyle: TextStyle | undefined;
	spacingScale: number;
}

/** Positions the wrapped lines inside the DrawingML text body's vertical insets. */
export function svgTextBaselines(
	lines: readonly TextSegment[][],
	geometry: SvgTextGeometry,
): number[] {
	const { bodyStyle, boxHeight, defaultFontSize, spacingScale } = geometry;
	const pitches = lines.map((line) => {
		const size =
			line.reduce(
				(largest, { style }) => Math.max(largest, style.fontSize ?? defaultFontSize),
				0,
			) || defaultFontSize;
		const paragraph = line[0]?.style;
		const exactPoints =
			paragraph?.lineSpacingExactPt ??
			(paragraph?.lineSpacing === undefined ? bodyStyle?.lineSpacingExactPt : undefined);
		const ratio = paragraph?.lineSpacing ?? bodyStyle?.lineSpacing ?? 1;
		const pitch =
			exactPoints !== undefined && Number.isFinite(exactPoints) && exactPoints > 0
				? (Math.round(exactPoints) || exactPoints) * (96 / 72)
				: size * POWERPOINT_SINGLE_LINE_PITCH * (Number.isFinite(ratio) && ratio > 0 ? ratio : 1);
		return { size, pitch: pitch * spacingScale };
	});
	const textHeight = pitches.reduce((sum, { pitch }) => sum + pitch, 0);
	const top = bodyStyle?.bodyInsetTop ?? 0;
	const freeHeight = boxHeight - top - (bodyStyle?.bodyInsetBottom ?? 0) - textHeight;
	let y = top;
	if (bodyStyle?.vAlign === 'bottom') y += freeHeight;
	if (bodyStyle?.vAlign === 'middle') y += freeHeight / 2;
	return pitches.map(({ size, pitch }) => {
		const baseline = y + powerPointBaseline(pitch, size);
		y += pitch;
		return baseline;
	});
}
