import type { PptxTextProperties } from '../core/types/element-base';
import type { XmlObject } from '../core/types/common';
import type { TextSegment, TextStyle } from '../core/types/text';
import { xmlAttr, xmlPath } from '../core/utils/xml-access';
import { resolveParagraphSpacingProperties } from '../core/utils/paragraph-spacing';
import { isRenderedBulletMarker } from '../core/utils/rendered-bullet-marker';
import { isParagraphSeparatorSegment } from '../editor/render/text-segment-paragraph-break';
import {
	measureSvgTextRun,
	svgEastAsianBreaks,
	svgTextLines,
	type SvgTextLineSpacing,
	type SvgTextMeasurer,
} from './svg-text-lines';

export interface SvgPhysicalTextLine {
	runs: TextSegment[];
	spacing: SvgTextLineSpacing;
	x: number;
	anchor: 'start' | 'middle' | 'end';
	/** The paragraph runs from right to left (`a:pPr/@rtl`). `anchor` stays the physical side. */
	rtl: boolean;
	/** `x` is the marker's left edge, its right edge in a right-to-left paragraph. */
	bullet?: { run: TextSegment; x: number } | undefined;
}

interface Paragraph {
	segments: TextSegment[];
	terminator?: TextSegment | undefined;
}

function splitParagraphs(segments: readonly TextSegment[]): Paragraph[] {
	let current: Paragraph = { segments: [] };
	const result = [current];
	for (const segment of segments) {
		if (isParagraphSeparatorSegment(segment)) {
			current.terminator = segment;
			current = { segments: [] };
			result.push(current);
		} else {
			current.segments.push(segment);
		}
	}
	return result;
}

/**
 * How a paragraph that holds one displayed equation (`m:oMathPara`) sets it: its own `m:jc`, else
 * centred (ECMA-376 22.1.2.51, `centerGroup`), whatever the paragraph's alignment.
 */
function equationAlignment(paragraph: readonly TextSegment[]): TextStyle['align'] | undefined {
	const [only, ...rest] = paragraph.filter((segment) => segment.text);
	const display = only?.equationXml?.['m:oMathPara'];
	if (!display || rest.length || typeof display !== 'object') return undefined;
	const jc = xmlAttr(xmlPath(display as XmlObject, 'm:oMathParaPr', 'm:jc'), 'm:val');
	return jc === 'left' || jc === 'right' ? jc : 'center';
}

interface Options {
	segments: readonly TextSegment[];
	prepare: (segments: TextSegment[]) => TextSegment[];
	body: TextStyle | undefined;
	indents: PptxTextProperties['paragraphIndents'];
	left: number;
	right: number;
	fontSize: number;
	fontFamily: string;
	fontScale: number;
	measure?: SvgTextMeasurer | undefined;
	/** Break a word that is longer than a line. */
	breakWords?: boolean | undefined;
	/** Text follows a long marker directly, not from the next tab stop. */
	stacked?: boolean | undefined;
	/** Tells lines of right-to-left text what stands beside them (`svg-line-direction.ts`). */
	markDirections?:
		| ((lines: TextSegment[][], rtl: boolean, source: readonly TextSegment[]) => void)
		| undefined;
}

/** PowerPoint's implicit DrawingML text tab interval, in slide pixels. */
const DEFAULT_TAB_INTERVAL = 48;

/** When a marker reaches the hanging indent, use the first tab beyond the marker's advance. */
function afterBullet(
	bodyStart: number,
	bulletStart: number,
	advance: number,
	tabStops: TextStyle['tabStops'],
	defaultTabSize: number | undefined,
): number {
	const markerRight = bulletStart + advance;
	if (markerRight <= bodyStart) return bodyStart;
	const next = tabStops?.find((tab) => tab.position > markerRight);
	if (next) return next.position;
	const interval = defaultTabSize && defaultTabSize > 0 ? defaultTabSize : DEFAULT_TAB_INTERVAL;
	return (Math.floor(markerRight / interval) + 1) * interval;
}

/** Wrap each paragraph in its own horizontal space and retain spacing at paragraph boundaries. */
export function layoutSvgParagraphs(options: Options): SvgPhysicalTextLine[] {
	const {
		segments,
		body,
		indents,
		left,
		right,
		fontSize,
		fontFamily,
		fontScale,
		measure,
		prepare,
		breakWords = false,
		stacked,
	} = options;
	const paragraphs = splitParagraphs(segments);
	return paragraphs.flatMap(({ segments: paragraph, terminator }, paragraphIndex) => {
		const carrier = paragraph[0] ?? terminator;
		const own =
			carrier?.paragraphProperties ??
			(body?.inheritedParagraphSpacing ? undefined : carrier?.style);
		const measured = indents?.[paragraphIndex];
		const margin =
			own?.paragraphMarginLeft ?? measured?.marginLeft ?? body?.paragraphMarginLeft ?? 0;
		const indent = own?.paragraphIndent ?? measured?.indent ?? body?.paragraphIndent ?? 0;
		const rtl = own?.rtl ?? carrier?.style.rtl ?? body?.rtl ?? false;
		const align = equationAlignment(paragraph) ?? own?.align ?? carrier?.style.align ?? body?.align;
		let start = margin + indent;
		// Right-to-left text measures its margin and indent from the right edge of the box.
		const trailing = own?.paragraphMarginRight ?? body?.paragraphMarginRight ?? 0;
		const fromEdge = (offset: number) => (rtl ? right - offset : left + offset);
		const prepared = prepare(paragraph);
		// PowerPoint draws no bullet on a paragraph without text (a space is text).
		if (carrier && isRenderedBulletMarker(carrier) && !prepared.slice(1).some((run) => run.text))
			prepared.shift();
		let bullet: SvgPhysicalTextLine['bullet'];
		if (
			start !== margin &&
			carrier &&
			isRenderedBulletMarker(carrier) &&
			prepared[0]?.text.trim() &&
			prepared.length > 1
		) {
			const marker = prepared[0];
			const run = { ...marker, text: marker.text.trimEnd() };
			const advance = measureSvgTextRun(run.text, run, fontSize, fontFamily, measure);
			// A marker that would hang past the inset edge moves both columns right; with a
			// first-line indent the marker stays at the margin and the text starts at the indent.
			const shift = Math.max(0, -start);
			const markerAt = indent > 0 ? margin : start + shift;
			const bodyAt = indent > 0 ? start : margin + shift;
			bullet = { run, x: fromEdge(markerAt) };
			prepared.shift();
			start = stacked
				? Math.max(bodyAt, markerAt + advance)
				: afterBullet(
						bodyAt,
						markerAt,
						advance,
						own?.tabStops ?? body?.tabStops,
						own?.defaultTabSize ?? body?.defaultTabSize,
					);
		}
		const width = (offset: number) =>
			body?.textWrap === 'none'
				? Number.POSITIVE_INFINITY
				: Math.max(1, right - left - trailing - offset);
		const lines = svgTextLines(prepared, width(margin), fontSize, fontFamily, measure, {
			firstLineWidth: width(start),
			breakAfterHyphen: true,
			breakWords,
			eastAsianBreaks: svgEastAsianBreaks({
				eaLineBreak: own?.eaLineBreak ?? body?.eaLineBreak,
				latinLineBreak: own?.latinLineBreak ?? body?.latinLineBreak,
			}),
		});
		options.markDirections?.(lines, rtl, prepared);
		const props = resolveParagraphSpacingProperties(own, body, carrier?.paragraphLevel);
		const applyEdgeSpacing = body?.spaceFirstLastParagraph === true;
		return lines.map((runs, index) => {
			const first = index === 0;
			const last = index === lines.length - 1;
			const lead = fromEdge(first ? start : margin);
			const from = rtl ? left + trailing : lead;
			const end = rtl ? lead : right - trailing;
			// Justified lines are not stretched; right-to-left ones start at the right all the same.
			const toEnd = align === 'right' || (rtl && align !== undefined && align !== 'left');
			const anchor = align === 'center' ? 'middle' : toEnd ? 'end' : 'start';
			const emptySize = terminator?.style.fontSize ?? carrier?.style.fontSize;
			const x = anchor === 'middle' ? (from + end) / 2 : anchor === 'end' ? end : from;
			if (first && bullet && anchor !== (rtl ? 'end' : 'start')) {
				// The marker keeps its distance from the text when the line is centred or set right.
				const advance = runs.reduce(
					(sum, run) => sum + measureSvgTextRun(run.text, run, fontSize, fontFamily, measure),
					0,
				);
				const toward = rtl ? 1 : -1;
				const textEdge = x + toward * (anchor === 'middle' ? advance / 2 : advance);
				bullet = { ...bullet, x: textEdge + bullet.x - lead };
			}
			return {
				runs,
				x,
				anchor,
				rtl,
				bullet: first ? bullet : undefined,
				spacing: {
					paragraph: props,
					spaceBefore:
						first && (paragraphIndex > 0 || applyEdgeSpacing)
							? Math.max(0, props.paragraphSpacingBefore ?? 0)
							: 0,
					spaceAfter:
						last && (paragraphIndex < paragraphs.length - 1 || applyEdgeSpacing)
							? Math.max(0, props.paragraphSpacingAfter ?? 0)
							: 0,
					emptyLineSize: emptySize === undefined ? undefined : emptySize * fontScale,
				},
			};
		});
	});
}
