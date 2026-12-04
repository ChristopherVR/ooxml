import type { PptxTextProperties } from '../core/types/element-base';
import type { TextSegment, TextStyle } from '../core/types/text';
import { resolveParagraphSpacingProperties } from '../core/utils/paragraph-spacing';
import { isRenderedBulletMarker } from '../core/utils/rendered-bullet-marker';
import { isParagraphSeparatorSegment } from '../editor/render/text-segment-paragraph-break';
import {
	measureSvgTextRun,
	svgTextLines,
	type SvgTextLineSpacing,
	type SvgTextMeasurer,
} from './svg-text-lines';

export interface SvgPhysicalTextLine {
	runs: TextSegment[];
	spacing: SvgTextLineSpacing;
	x: number;
	anchor: 'start' | 'middle' | 'end';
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
		const end = right - (own?.paragraphMarginRight ?? body?.paragraphMarginRight ?? 0);
		const align = own?.align ?? carrier?.style.align ?? body?.align;
		let start = margin + indent;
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
			bullet = { run, x: left + markerAt };
			prepared.shift();
			start = afterBullet(
				bodyAt,
				markerAt,
				advance,
				own?.tabStops ?? body?.tabStops,
				own?.defaultTabSize ?? body?.defaultTabSize,
			);
		}
		const width = (offset: number) =>
			body?.textWrap === 'none' ? Number.POSITIVE_INFINITY : Math.max(1, end - left - offset);
		const lines = svgTextLines(prepared, width(margin), fontSize, fontFamily, measure, {
			firstLineWidth: width(start),
			breakAfterHyphen: true,
		});
		const props = resolveParagraphSpacingProperties(own, body, carrier?.paragraphLevel);
		const applyEdgeSpacing = body?.spaceFirstLastParagraph === true;
		return lines.map((runs, index) => {
			const first = index === 0;
			const last = index === lines.length - 1;
			const from = left + (first ? start : margin);
			const anchor = align === 'center' ? 'middle' : align === 'right' ? 'end' : 'start';
			const emptySize = terminator?.style.fontSize ?? carrier?.style.fontSize;
			return {
				runs,
				x: anchor === 'middle' ? (from + end) / 2 : anchor === 'end' ? end : from,
				anchor,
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
