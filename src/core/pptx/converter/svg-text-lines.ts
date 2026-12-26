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
	type FontAdvanceTable,
} from '../../text/font-metrics/font-advance-widths.generated';
import { measureTextWidth } from '../../diagram/layout/smartart-text-wrap-fit';
import { kinsokuLanguage, kinsokuSets, type KinsokuSets } from '../../text/kinsoku';
import { isEastAsianChar } from '../../text/east-asian';
import { wrapStyledRuns, type WrapStyledRunsOptions } from '../../text/wrap-styled-runs';
import type { SvgTextSegment } from './svg-text-runs';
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

/** Full-width characters are one em wide; the tables only hold Latin advances. */
function tableTextWidth(content: string, size: number, table: FontAdvanceTable): number {
	let wide = 0;
	let narrow = '';
	for (const character of content) {
		if (isEastAsianChar(character) && !/[\uFF61-\uFFDC\uFFE8-\uFFEE]/u.test(character)) wide++;
		else narrow += character;
	}
	return wide * size + measureTextWidth(narrow, size, table);
}

export function measureSvgTextRun(
	content: string,
	segment: TextSegment,
	fontSize: number,
	fontFamily: string,
	measure?: SvgTextMeasurer,
): number {
	const { drawing } = segment as SvgTextSegment;
	if (drawing) return drawing.widthPx;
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
			: tableTextWidth(content, size, table);
	return Math.max(0, advance + svgCharacterSpacing(segment.style) * [...content].length);
}

const NO_PROHIBITIONS: KinsokuSets = { noStart: '', noEnd: '' };

/**
 * Where a line may end inside a run's East Asian text, under the paragraph's `eaLnBrk` and
 * `latinLnBrk`. PowerPoint keeps Korean words whole unless `latinLnBrk` is on (the same rules as
 * `text-east-asian-breaks` in `ooxml-ui/pptx`); text whose run names no East Asian language takes
 * the Japanese line-start and line-end sets.
 */
export function svgEastAsianBreaks(paragraph?: TextStyle) {
	return ({ text, style }: TextSegment): KinsokuSets | undefined => {
		const language =
			kinsokuLanguage(style.language) ?? (/\p{Script=Hangul}/u.test(text) ? 'ko' : 'ja');
		if (language === 'ko' && !paragraph?.latinLineBreak) return undefined;
		return paragraph?.eaLineBreak === false ? NO_PROHIBITIONS : kinsokuSets(language);
	};
}

/** Basic horizontal wrapping for static exports. Unknown fonts use fallback metrics. */
export function svgTextLines(
	segments: TextSegment[],
	width: number,
	fontSize: number,
	fontFamily: string,
	measure?: SvgTextMeasurer,
	options?: WrapStyledRunsOptions<TextSegment>,
): TextSegment[][] {
	return wrapStyledRuns(
		segments.map((segment) => ({
			...segment,
			text: isParagraphSeparatorSegment(segment) || segment.isLineBreak ? '\n' : segment.text,
		})),
		width,
		(content, segment) => measureSvgTextRun(content, segment, fontSize, fontFamily, measure),
		{ eastAsianBreaks: svgEastAsianBreaks(), ...options },
	);
}

export interface SvgTextLineSpacing {
	paragraph: TextStyle | undefined;
	spaceBefore: number;
	spaceAfter: number;
	/** The paragraph mark gives a blank line its font size. */
	emptyLineSize?: number | undefined;
}

export type SvgLine = TextSegment[] | { runs: TextSegment[]; spacing: SvgTextLineSpacing };

export interface SvgTextGeometry {
	boxHeight: number;
	defaultFontSize: number;
	defaultFontFamily?: string;
	bodyStyle: TextStyle | undefined;
	/** Normal autofit's line spacing reduction, subtracted from each proportional ratio. */
	lineSpacingReduction?: number | undefined;
	/** Columns the lines flow through, one after another. Default 1. */
	columns?: number | undefined;
	/** The single line space of a line, when it is not 1.2 times the text size. */
	pitch?:
		| ((lines: readonly SvgLine[], index: number, geometry: SvgTextGeometry) => number)
		| undefined;
}

/** The columns of a text body (`a:bodyPr/@numCol`), which the format caps at 16. */
export function svgTextColumnCount(body: TextStyle | undefined): number {
	const count = Math.round(Number(body?.columnCount ?? 1));
	return Number.isFinite(count) ? Math.max(1, Math.min(16, count)) : 1;
}

/** Fills one column after another; what is too much for all of them stays in the last one. */
export function flowLines(metrics: ReturnType<typeof lineMetrics>, room: number, columns: number) {
	let column = 0;
	let y = 0;
	let tallest = 0;
	const places = metrics.map(({ height, spaceAfter, paragraphBefore }) => {
		if (y > 0 && column < columns - 1 && y + height - spaceAfter > room + 0.01) {
			column++;
			// The space before a paragraph is not kept at the top of a further column.
			y = -paragraphBefore;
		}
		y += height;
		tallest = Math.max(tallest, y);
		return column;
	});
	return { places, tallest };
}

/** The baseline and the column of each wrapped line inside the text body's vertical insets. */
export function placeSvgTextLines(
	lines: readonly SvgLine[],
	geometry: SvgTextGeometry,
): { baseline: number; column: number }[] {
	const metrics = lineMetrics(lines, geometry);
	const { bodyStyle, boxHeight, columns = 1 } = geometry;
	const inset = bodyStyle?.bodyInsetTop ?? 0;
	const room = boxHeight - inset - (bodyStyle?.bodyInsetBottom ?? 0);
	const { places, tallest } = flowLines(metrics, room, columns);
	let start = inset;
	if (bodyStyle?.vAlign === 'bottom') start += room - tallest;
	if (bodyStyle?.vAlign === 'middle') start += (room - tallest) / 2;
	let y = start;
	let current = 0;
	return metrics.map(({ size, pitch, descent, height, spaceBefore, paragraphBefore }, index) => {
		const column = places[index] ?? 0;
		if (column !== current) y = start - paragraphBefore;
		current = column;
		const baseline = y + spaceBefore + powerPointBaseline(pitch, size, descent);
		y += height;
		return { baseline, column };
	});
}

/** The baselines of the wrapped lines. */
export const svgTextBaselines = (lines: readonly SvgLine[], geometry: SvgTextGeometry): number[] =>
	placeSvgTextLines(lines, geometry).map(({ baseline }) => baseline);

/** The height of the lines themselves, without the body's insets. */
export const svgTextHeight = (lines: readonly SvgLine[], geometry: SvgTextGeometry): number =>
	lineMetrics(lines, geometry).reduce((sum, { height }) => sum + height, 0);

/** Fit a text body whose normal autofit has no saved font scale. */
export function fitSvgText(
	geometry: SvgTextGeometry,
	layout: (scale: number) => SvgLine[],
): number {
	const { boxHeight, bodyStyle, defaultFontSize, columns = 1 } = geometry;
	const room = boxHeight - (bodyStyle?.bodyInsetTop ?? 0) - (bodyStyle?.bodyInsetBottom ?? 0);
	if (room <= 0) return 1;
	const fits = (scale: number) =>
		flowLines(
			lineMetrics(layout(scale), { ...geometry, defaultFontSize: defaultFontSize * scale }),
			room,
			columns,
		).tallest <= room;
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

export function lineMetrics(lines: readonly SvgLine[], geometry: SvgTextGeometry) {
	const { bodyStyle, defaultFontFamily, defaultFontSize, lineSpacingReduction = 0 } = geometry;
	return lines.map((entry, index) => {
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
		const natural = geometry.pitch?.(lines, index, geometry) ?? size * POWERPOINT_SINGLE_LINE_PITCH;
		const pitch =
			exactPoints !== undefined && Number.isFinite(exactPoints) && exactPoints > 0
				? (Math.round(exactPoints) || exactPoints) * PIXELS_PER_POINT
				: natural *
					Math.max(0.001, (Number.isFinite(ratio) && ratio > 0 ? ratio : 1) - lineSpacingReduction);
		const family =
			runs.find(({ style }) => (style.fontSize ?? defaultFontSize) === size)?.style.fontFamily ??
			defaultFontFamily;
		const metrics = family ? officeFontVerticalMetrics(family) : undefined;
		const descent = metrics ? powerPointDescent(size, metrics) : undefined;
		// An equation taller than its line pushes the lines around it apart.
		const above = powerPointBaseline(pitch, size, descent);
		let over = 0;
		let under = 0;
		for (const { drawing } of runs as SvgTextSegment[]) {
			if (!drawing) continue;
			over = Math.max(over, drawing.heightPx - drawing.descentPx - above);
			under = Math.max(under, drawing.descentPx - (pitch - above));
		}
		const spaceBefore = (spacing?.spaceBefore ?? 0) + over;
		return {
			size,
			natural,
			pitch,
			spaceBefore,
			paragraphBefore: spacing?.spaceBefore ?? 0,
			spaceAfter: spacing?.spaceAfter ?? 0,
			height: spaceBefore + pitch + under + (spacing?.spaceAfter ?? 0),
			descent,
		};
	});
}
