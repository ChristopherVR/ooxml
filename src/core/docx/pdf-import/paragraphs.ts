/**
 * Paragraphs from lines: consecutive lines stay together while their spacing, size, weight and
 * left edge match and the line before reaches the right margin; hyphenated line ends rejoin. Each
 * paragraph gets its alignment, indents and spacing from where its lines sit in the text area.
 */
import { markerOf } from './list-markers';
import type { Fragment, Line } from './lines';
import type { ListItem } from './lists';
import type { FloatingText } from './rotated';
import { firstWordWidth } from './sublines';

/** Allow for sub-point differences between PDF text extents and Word line fitting. */
export const RIGHT_MARGIN_CUSHION = 1;

export interface TextArea {
	left: number;
	right: number;
}

export type Alignment = 'left' | 'center' | 'right' | 'both';

export interface ParagraphBlock {
	kind: 'paragraph';
	page: number;
	lines: Line[];
	fragments: Fragment[];
	align: Alignment;
	/** Points from the text area's left edge. */
	indentLeft: number;
	indentRight?: number;
	/** First line relative to the others (negative hangs). */
	firstLine: number;
	/** Extra space above the paragraph, in points. */
	spaceBefore: number;
	spaceAfter?: number;
	/** Line spacing as a multiple of single spacing (1 for one-line paragraphs). */
	lineSpacing: number;
	/** Measured line spacing in points when single spacing cannot be inferred reliably. */
	exactLineSpacing?: number;
	size: number;
	heading?: HeadingLevel;
	/** The paragraph continues on the next page in the PDF. */
	continues?: boolean;
	/** A list item (its typed marker removed), set by `assignLists`. */
	list?: ListItem;
	/** Tab stops (right-aligned, with a leader) for dot leaders. */
	tabs?: import('./leaders').LeaderTab[];
	/** Bookmarks starting at the paragraph (targets of internal links). */
	bookmarks?: string[];
	/** Text boxes anchored to the paragraph (rotated text). */
	floats?: FloatingText[];
	/** Vector drawings anchored to the paragraph. */
	drawings?: import('./drawings').VectorDrawing[];
	/** Pictures anchored to the page (background images, single-page header logos). */
	anchoredPictures?: import('./package').PictureBlock[];
	/** Box border drawn around this paragraph (`w:pBdr`), converted from a surrounding frame (#575). */
	border?: import('./lines').ParagraphFrame['border'];
	/** Paragraph background shading (`w:shd`, `#rrggbb`), converted from a backing rectangle (#609). */
	shading?: string;
	/** Start this paragraph on a new page (`w:pageBreakBefore`, #608). */
	pageBreakBefore?: boolean;
	/** Blank pages (only a header and a footer) that come before this block in the PDF. */
	blankPagesBefore?: number;
	/** Start this paragraph in the next column. */
	columnBreakBefore?: boolean;
}

export type HeadingLevel = 1 | 2 | 3 | 4 | 5 | 6;

/** Whether two lines belong to different structure elements of a tagged file. */
function elementChange(previous: Line, line: Line): boolean {
	const last = [...previous.fragments].reverse().find((fragment) => fragment.text.trim());
	const first = line.fragments.find((fragment) => fragment.text.trim());
	return (
		last?.element !== undefined && first?.element !== undefined && last.element !== first.element
	);
}

const TERMINAL = /[.!?:;\u2026\u00bb\u201d"')\]]\s*$/;
/** The first fragment of the line's text: a list marker drawn on its own is skipped (#697). */
function textFragment(line: Line): Fragment | undefined {
	const inked = line.fragments.filter((fragment) => fragment.text.trim());
	const marker = inked.length > 1 ? markerOf(line) : undefined;
	if (marker && inked[0]!.text.trim() === marker.label) return inked[1];
	return inked[0];
}

/** A face's single line height as a multiple of the font size, when it is known. */
function faceHeight(font: Fragment['font'] | undefined): number | undefined {
	if (font?.lineHeightEm !== undefined) return font.lineHeightEm;
	const family = font?.family.toLowerCase() ?? '';
	if (/^(calibri|cambria|candara|consolas|corbel|constantia)$/.test(family)) return 1.2236;
	if (/^(arial|helvetica|times new roman|courier new)$/.test(family)) return 1.15;
	return undefined;
}

/**
 * Single spacing as a multiple of the font size, when the face's line height is known. The face
 * is the item text's, not a bullet's drawn in a symbol or other face before it (#697).
 */
function singleSpacing(line: Line): number | undefined {
	return faceHeight(textFragment(line)?.font);
}

/** Word's single line height for a line: that of its tallest run, a list marker's included. */
function lineHeight(line: Line): number {
	const heights = line.fragments
		.filter((fragment) => fragment.text.trim())
		.map((fragment) => fragment.size * (faceHeight(fragment.font) ?? 1.17));
	return heights.length ? Math.max(...heights) : line.size * 1.17;
}

/** The part of a line's height above its baseline (the rest is below), as Word lays lines out. */
const ASCENT_SHARE = 0.8;

/** Joins a paragraph's lines into fragments, rejoining hyphenated words and adding line spaces. */
function joinLines(lines: Line[]): Fragment[] {
	const out: Fragment[] = [];
	lines.forEach((line, index) => {
		const fragments = line.fragments.map((fragment) => ({ ...fragment }));
		const next = lines[index + 1];
		const last = fragments[fragments.length - 1];
		if (last && next) {
			const hyphen =
				/[-\u00ad]$/.test(last.text.trimEnd()) && /^\s*[a-z\u00df-\u00ff]/.test(next.text);
			if (hyphen) last.text = last.text.trimEnd().replace(/[-\u00ad]$/, '');
			else if (!/\s$/.test(last.text)) last.text += ' ';
		}
		out.push(...fragments);
	});
	if (out.length) out[out.length - 1]!.text = out[out.length - 1]!.text.trimEnd();
	return out;
}

function alignment(lines: Line[], area: TextArea, pageWidth?: number): Alignment {
	const width = area.right - area.left;
	const tolerance = Math.max(3, lines[0]!.size * 0.4);
	const centered = lines.every((line) => {
		const before = line.left - area.left;
		const after = area.right - line.right;
		if (before > 2 * line.size && Math.abs(before - after) < tolerance * 1.5) return true;
		if (
			pageWidth !== undefined &&
			before > 2 * line.size &&
			Math.abs((line.left + line.right) / 2 - pageWidth / 2) < tolerance * 1.5
		)
			return true;
		return false;
	});
	if (centered) return 'center';
	const rightEdge =
		pageWidth !== undefined ? Math.max(area.right, pageWidth - area.left) : area.right;
	const flushRight = lines.every(
		(line) =>
			Math.abs(area.right - line.right) < tolerance ||
			(pageWidth !== undefined && Math.abs(rightEdge - line.right) < tolerance),
	);
	const leftEdges = new Set(lines.map((line) => Math.round(line.left)));
	if (
		flushRight &&
		!markerOf(lines[0]!) &&
		(lines.length === 1 ? lines[0]!.left - area.left > width * 0.3 : leftEdges.size > 1)
	)
		return 'right';
	if (
		lines.length > 1 &&
		lines.slice(0, -1).every((line) => Math.abs(area.right - line.right) < tolerance)
	)
		return 'both';
	return 'left';
}

/** Where the words of a line after its first start, points (spread evenly over a fragment's width). */
function wordStarts(line: Line): number[] {
	const out: number[] = [];
	line.fragments.forEach((fragment, index) => {
		const { text } = fragment;
		const at = (chars: number) => fragment.x + (fragment.width * chars) / Math.max(1, text.length);
		for (let char = 0; char < text.length; char++) {
			if (!text[char]!.trim()) continue;
			const start = char === 0 ? index > 0 : !text[char - 1]!.trim();
			if (start) out.push(at(char));
		}
	});
	return out;
}

/**
 * `wrapped`: a line that ends short of the right edge still goes on when the next line's first
 * word would not have fitted after it (narrow table cells).
 */
export function buildParagraphs(
	lines: Line[],
	area: TextArea,
	bodySize: number,
	options: { wrapped?: boolean; pageWidth?: number } = {},
): ParagraphBlock[] {
	const groups: Line[][] = [];
	let current: Line[] = [];
	for (const line of lines) {
		const previous = current[current.length - 1];
		if (!previous) {
			current.push(line);
			continue;
		}
		const spacing = line.baseline - previous.baseline;
		const single = previous.size * (singleSpacing(previous) ?? 1.17);
		const preceding = current.at(-2);
		const expected = preceding
			? previous.baseline - preceding.baseline
			: single * (options.wrapped ? 1.2 : 1.1);
		const sizeChange = Math.abs(line.size - previous.size) > 0.1 * previous.size;
		const shortLine =
			previous.right < area.right - Math.max(3 * previous.size, 0.12 * (area.right - area.left)) &&
			!(
				options.wrapped &&
				previous.right + 0.25 * previous.size + firstWordWidth(line) > area.right - 1
			);
		const firstLineIndent = current.length === 1 && line.left < previous.left - 1;
		const listContinuation = !!markerOf(current[0]!) && line.left > current[0]!.left + 2;
		// A hanging paragraph: the second line starts under a word of the first (the text after a
		// typed label and a tab), the first ran on to the right edge.
		const hanging =
			current.length === 1 &&
			line.left > previous.left + 1 &&
			!shortLine &&
			wordStarts(previous).some((x) => Math.abs(x - line.left) < Math.max(1.5, 0.15 * line.size));
		const leftShift =
			Math.abs(line.left - previous.left) > previous.size &&
			!firstLineIndent &&
			!listContinuation &&
			!hanging;
		// A line that runs to the right edge (justified) is not a paragraph's last: a bold line in it
		// (a name, a defined term) goes on with the same paragraph.
		const full =
			area.right - previous.right < Math.max(3, 0.4 * previous.size) &&
			(Math.abs(line.left - previous.left) <= previous.size || hanging);
		const weightChange = line.bold !== previous.bold && !full;
		// A number or a dash typed in running text that wraps to the start of a line ("... under
		// article 12, / 1° of the code") is not a list item: the line before ran on to the edge.
		const marker = markerOf(line);
		const inText = !!marker && !marker.strong && marker.gap < 0.6 * line.size && full;
		const centeredRun =
			alignment([previous], area) === 'center' && alignment([line], area) === 'center';
		const brk =
			spacing > Math.max(expected * 1.3 + 1, single * 1.35) ||
			spacing < 0 ||
			line.senderLine ||
			previous.senderLine ||
			previous.paragraphFrame !== line.paragraphFrame ||
			sizeChange ||
			weightChange ||
			(!!marker && !inText) ||
			elementChange(previous, line) ||
			(shortLine && !centeredRun) ||
			(leftShift && !centeredRun);
		if (brk) {
			groups.push(current);
			current = [line];
		} else current.push(line);
	}
	if (current.length) groups.push(current);

	const blocks: ParagraphBlock[] = [];
	let previousBottom: number | undefined;
	let previousSpacing = 0;
	let previousHeight = 0;
	for (const group of groups) {
		const first = group[0]!;
		const frame = first.paragraphFrame;
		const textArea = frame ?? area;
		const align = first.senderLine
			? 'right'
			: alignment(group, textArea, frame ? undefined : options.pageWidth);
		const rest = group.length > 1 ? group.slice(1) : group;
		const restLeft = Math.min(...rest.map((line) => line.left));
		const indentLeft =
			align === 'left' || align === 'both'
				? Math.max(0, restLeft - area.left)
				: frame
					? frame.left - area.left
					: 0;
		const firstLine = align === 'left' || align === 'both' ? first.left - restLeft : 0;
		const gaps = group.slice(1).map((line, index) => line.baseline - group[index]!.baseline);
		const meanGap = gaps.length ? gaps.reduce((sum, gap) => sum + gap, 0) / gaps.length : 0;
		const size = Math.max(...group.map((line) => line.size));
		const single = singleSpacing(first);
		const rawSpacing = meanGap && single ? meanGap / (size * single) : 1;
		const exact = meanGap > 0 && (!single || rawSpacing < 0.985 || rawSpacing > 3);
		const lineSpacing =
			exact || Math.abs(rawSpacing - 1) < 0.015 ? 1 : Math.round(rawSpacing * 240) / 240;
		// From the previous baseline: the previous line's part below its baseline, then this line's
		// part above its own; a taller or shorter line than the one before moves its baseline.
		const normal = previousSpacing
			? previousSpacing + ASCENT_SHARE * (lineHeight(first) - previousHeight)
			: first.size * (single ?? 1.17);
		const spaceBefore =
			previousBottom === undefined ? 0 : Math.max(0, first.baseline - previousBottom - normal);
		const block: ParagraphBlock = {
			kind: 'paragraph',
			page: first.page,
			lines: group,
			fragments: joinLines(group),
			align,
			indentLeft: Math.abs(indentLeft) < 2 ? 0 : indentLeft,
			firstLine: Math.abs(firstLine) < 2 ? 0 : firstLine,
			spaceBefore: spaceBefore < 2 ? 0 : spaceBefore,
			lineSpacing,
			...(exact ? { exactLineSpacing: meanGap } : {}),
			...(frame ? { border: frame.border, indentRight: area.right - frame.right } : {}),
			...(first.senderLine
				? { indentRight: Math.max(0, area.right + RIGHT_MARGIN_CUSHION - first.right) }
				: {}),
			...(frame?.shading ? { shading: frame.shading } : {}),
			size,
		};
		// Larger or bold short lines are headings; italic display text (a pull quote) is not.
		const italic = block.fragments.every(
			(fragment) => fragment.font.italic || !fragment.text.trim(),
		);
		if (
			group.length <= 3 &&
			!italic &&
			(size >= bodySize * 1.25 ||
				(first.bold && size >= bodySize * 1.1 && group.length === 1 && !TERMINAL.test(first.text)))
		)
			block.heading = 1;
		blocks.push(block);
		previousBottom = group[group.length - 1]!.baseline;
		previousSpacing = meanGap || lineHeight(first) * lineSpacing;
		previousHeight = exact ? meanGap : lineHeight(group[group.length - 1]!);
	}
	return blocks;
}

/** Ranks heading candidates by size: the largest is Heading 1, then 2 and 3. */
export function rankHeadings(blocks: ParagraphBlock[]): void {
	const sizes = [
		...new Set(
			blocks.filter((block) => block.heading).map((block) => Math.round(block.size * 2) / 2),
		),
	].sort((a, b) => b - a);
	for (const block of blocks)
		if (block.heading)
			block.heading = Math.min(3, sizes.indexOf(Math.round(block.size * 2) / 2) + 1) as 1 | 2 | 3;
}

/** Whether a paragraph ending a page goes on at the top of the next. */
export function continuesOnNextPage(last: ParagraphBlock, next: ParagraphBlock): boolean {
	const end = last.lines[last.lines.length - 1]!;
	const start = next.lines[0]!;
	return (
		!last.border &&
		!next.border &&
		!last.heading &&
		!next.heading &&
		!end.senderLine &&
		!start.senderLine &&
		last.align === next.align &&
		Math.abs(end.size - start.size) < 0.5 &&
		end.bold === start.bold &&
		!TERMINAL.test(end.text) &&
		!markerOf(start)
	);
}
