/**
 * Reading text for the design rules, and a cautious estimate of the room it needs. There is no
 * font measuring here: the estimate errs on the large side, so an idea is dropped rather than
 * offered with clipped text.
 *
 * @module pptx/designer/text
 */
import type {
	PptxElement,
	ShapePptxElement,
	TextPptxElement,
	TextSegment,
	TextStyle,
} from '../core/types';
import { isParagraphSeparatorSegment } from '../core/utils/text-segment-paragraph-break';

export interface DesignParagraph {
	text: string;
	level: number;
	isNumbered: boolean;
	/** Largest font size, px. */
	fontSize: number;
	isBold: boolean;
	/** Space before and after, px. */
	spacing: number;
	/** Line height as a multiple of the font's own. */
	lineSpacing: number;
	/** Line height that does not depend on the font, px. */
	exactLine?: number | undefined;
	/** Space the paragraph leaves on both sides, px. */
	margins: number;
}

/** 18 pt, the size of text that sets none. */
const DEFAULT_FONT_SIZE = 24;
const DEFAULT_INSET_X = 9.6;
const DEFAULT_INSET_Y = 4.8;
/** The height of a line as a multiple of the font size. */
const LINE_HEIGHT = 1.2;
/** Space between the text columns an idea sets, px. */
export const COLUMN_SPACING = 24;
/** Estimated widths are raised by this much. */
const CAUTION = 1.05;

/** The text the loader draws a bullet or number with, as a segment before the paragraph's own. */
const MARKER = /^\s*(?:[^\p{L}\p{N}\s]{1,2}|[\p{L}\p{N}]{1,6}[.)]|\([\p{L}\p{N}]{1,6}\))\s$/u;
const WIDE = /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE6F\uFF00-\uFF60]/u;

export function isTextElement(element: PptxElement): element is TextPptxElement | ShapePptxElement {
	return element.type === 'text' || element.type === 'shape';
}

/** Whether the text runs in lines across the slide, not down it. */
export function hasUprightText(element: PptxElement): boolean {
	const direction = isTextElement(element) ? element.textStyle?.textDirection : undefined;
	return direction === undefined || direction === 'horizontal';
}

function paragraphOf(
	segments: readonly TextSegment[],
	box: TextStyle | undefined,
): DesignParagraph {
	const bullet = segments.find((segment) => segment.bulletInfo);
	const own = segments.filter((segment) => segment !== bullet || !MARKER.test(segment.text));
	const text = own.map((segment) => (segment.isLineBreak ? '\n' : segment.text)).join('');
	const level =
		segments.find((segment) => segment.paragraphLevel !== undefined)?.paragraphLevel ?? 0;
	const first = segments[0]?.style;
	const inherited = box?.inheritedParagraphSpacing?.[level];
	const exactPt = first?.lineSpacingExactPt ?? inherited?.lineSpacingExactPt;
	const sizes = segments
		.map((segment) => segment.style.fontSize)
		.filter((size): size is number => typeof size === 'number' && size > 0);
	return {
		text: text.trim(),
		level,
		isNumbered: bullet?.bulletInfo?.autoNumType !== undefined,
		fontSize: sizes.length > 0 ? Math.max(...sizes) : (box?.fontSize ?? DEFAULT_FONT_SIZE),
		isBold: segments.some((segment) => segment.style.bold ?? box?.bold),
		spacing:
			(first?.paragraphSpacingBefore ?? inherited?.paragraphSpacingBefore ?? 0) +
			(first?.paragraphSpacingAfter ?? inherited?.paragraphSpacingAfter ?? 0),
		lineSpacing: first?.lineSpacing ?? inherited?.lineSpacing ?? box?.lineSpacing ?? 1,
		exactLine: exactPt === undefined ? undefined : (exactPt * 4) / 3,
		margins: Math.max(0, first?.paragraphMarginLeft ?? 0) + (first?.paragraphMarginRight ?? 0),
	};
}

/** The paragraphs with words in them; an automatic number or bullet is not part of the text. */
export function paragraphsOf(element: PptxElement): DesignParagraph[] {
	if (!isTextElement(element)) return [];
	const style = element.textStyle;
	const groups: TextSegment[][] = [[]];
	if (element.textSegments?.length) {
		for (const segment of element.textSegments) {
			if (isParagraphSeparatorSegment(segment)) groups.push([]);
			else groups[groups.length - 1]!.push(segment);
		}
	} else {
		groups.length = 0;
		for (const text of (element.text ?? '').split('\n'))
			groups.push([{ text, style: style ?? {} }]);
	}
	return groups.map((group) => paragraphOf(group, style)).filter(({ text }) => text !== '');
}

/** A cautious estimate of the width of one line of text, px. */
export function wordWidth(word: string, fontSize: number, isBold: boolean): number {
	let units = 0;
	for (const character of word) {
		if (WIDE.test(character)) units += 1;
		else if (/[\p{Lu}MWmw@%&]/u.test(character)) units += 0.68;
		else if (/[iljtf.,;:'!|()[\] ]/u.test(character)) units += 0.32;
		else units += 0.54;
	}
	return units * fontSize * CAUTION * (isBold ? 1.07 : 1);
}

/** Lines `text` takes in `width`, or `undefined` when one word is wider than that. */
export function lineCount(
	text: string,
	width: number,
	fontSize: number,
	isBold: boolean,
): number | undefined {
	let lines = 0;
	for (const forced of text.split('\n')) {
		let used = 0;
		lines += 1;
		// Text without spaces between words may break after every wide character.
		for (const word of forced.match(/\s+|[^\s]+/gu) ?? []) {
			for (const part of WIDE.test(word) ? word : [word]) {
				const size = wordWidth(part, fontSize, isBold);
				if (used + size <= width) used += size;
				else if (part.trim() === '') used = width;
				else if (size > width) return undefined;
				else {
					lines += 1;
					used = size;
				}
			}
		}
	}
	return lines;
}

export interface TextRoom {
	width: number;
	/** Text columns side by side in that width; without it, those the element has. */
	columns?: number | undefined;
	/** Factor on every font size. */
	scale?: number | undefined;
}

/** Height the element's text needs in `room`, insets included; `undefined` when a word does not fit. */
export function textHeight(element: PptxElement, room: TextRoom): number | undefined {
	if (!isTextElement(element)) return 0;
	const { scale = 1 } = room;
	const style = element.textStyle;
	const columns = Math.max(1, room.columns ?? style?.columnCount ?? 1);
	const insetX =
		(style?.bodyInsetLeft ?? DEFAULT_INSET_X) + (style?.bodyInsetRight ?? DEFAULT_INSET_X);
	const insetY =
		(style?.bodyInsetTop ?? DEFAULT_INSET_Y) + (style?.bodyInsetBottom ?? DEFAULT_INSET_Y);
	const spacing = room.columns === undefined ? (style?.columnSpacing ?? 0) : COLUMN_SPACING;
	const gaps = (columns - 1) * spacing;
	const width = (room.width - insetX - gaps) / columns;
	let height = 0;
	let tallest = 0;
	for (const paragraph of paragraphsOf(element)) {
		const fontSize = paragraph.fontSize * scale;
		// Room for the indent of each level.
		const levels = paragraph.level > 0 || columns > 1 ? (paragraph.level + 1) * fontSize : 0;
		const indent = Math.max(levels, paragraph.margins);
		const lines = lineCount(paragraph.text, width - indent, fontSize, paragraph.isBold);
		if (lines === undefined) return undefined;
		const line =
			paragraph.exactLine ?? fontSize * LINE_HEIGHT * Math.max(0.9, paragraph.lineSpacing);
		const own = lines * line;
		height += own + paragraph.spacing;
		tallest = Math.max(tallest, own + paragraph.spacing);
	}
	// Columns fill one after the other, and a paragraph may break badly between them.
	const perColumn = columns > 1 ? Math.max(tallest, height / columns + tallest / 2) : height;
	return perColumn + insetY;
}
