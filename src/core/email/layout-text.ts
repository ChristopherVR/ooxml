// Paragraphs as lines: styled runs and pictures broken at spaces (inside a word only when the
// word alone is wider than the line), aligned, with backgrounds behind button-styled runs, link
// areas, underlines and list markers. Text whose colour would vanish on the background it lands
// on is printed black (or white on a dark background).

import type { PdfImageResource } from '../pdf/write/index';
import { bidiParagraph } from './layout-bidi';
import type { EmailParagraph } from './html-blocks';
import { legibleColor, type Op, type Run, type Slice } from './layout-ops';
import type { EmailDrawing } from './svg-drawing';

export const INDENT = 22;
const LINK = '0563C1';

export type Item =
	| { kind: 'text'; run: Run }
	| {
			kind: 'atom';
			width: number;
			height: number;
			resource?: PdfImageResource;
			drawing?: EmailDrawing;
			background?: string;
			pad?: number;
			/** Where it stands in its paragraph's text (`layout-bidi`). */
			offset?: number;
	  };

export interface TextMeasure {
	measure(run: Run): number;
}

export interface Placed {
	item: Item;
	width: number;
}

/** Break `items` into lines no wider than `width`, or `width(line)` for each line. */
export function breakItems(
	flow: TextMeasure,
	items: readonly Item[],
	widthOf: number | ((line: number) => number),
): Placed[][] {
	const lines: Placed[][] = [[]];
	let used = 0;
	let width = typeof widthOf === 'number' ? widthOf : widthOf(0);
	const line = () => lines[lines.length - 1]!;
	const push = (item: Item, itemWidth: number) => {
		const last = line().at(-1);
		if (item.kind === 'text' && last?.item.kind === 'text' && sameStyle(last.item.run, item.run)) {
			last.item = {
				kind: 'text',
				run: { ...last.item.run, text: last.item.run.text + item.run.text },
			};
			last.width += itemWidth;
		} else line().push({ item, width: itemWidth });
		used += itemWidth;
	};
	const newLine = () => {
		trimEnd(flow, line());
		lines.push([]);
		used = 0;
		if (typeof widthOf !== 'number') width = widthOf(lines.length - 1);
	};
	for (const item of items) {
		if (item.kind === 'atom') {
			if (used > 0 && used + item.width > width) newLine();
			push(item, item.width);
			continue;
		}
		const run = item.run;
		if (run.text === '\n') {
			newLine();
			continue;
		}
		let offset = run.offset;
		for (const word of run.text.match(/\S+\s*|\s+/gu) ?? []) {
			const piece = { ...run, text: word, ...(offset !== undefined && { offset }) };
			if (offset !== undefined) offset += word.length;
			const full = flow.measure(piece);
			const bare = flow.measure({ ...run, text: word.trimEnd() });
			if (used > 0 && used + bare > width) {
				newLine();
				if (!word.trim()) continue;
			}
			if (bare <= width) {
				push({ kind: 'text', run: piece }, full);
				continue;
			}
			let at = piece.offset;
			for (const character of word) {
				const glyph = { ...run, text: character, ...(at !== undefined && { offset: at }) };
				if (at !== undefined) at += character.length;
				const advance = flow.measure(glyph);
				if (used > 0 && used + advance > width) newLine();
				push({ kind: 'text', run: glyph }, advance);
			}
		}
	}
	trimEnd(flow, line());
	return lines;
}

const sameStyle = (a: Run, b: Run) =>
	a.size === b.size &&
	!!a.bold === !!b.bold &&
	!!a.italic === !!b.italic &&
	!!a.underline === !!b.underline &&
	!!a.strike === !!b.strike &&
	!!a.monospace === !!b.monospace &&
	a.family === b.family &&
	a.color === b.color &&
	a.href === b.href &&
	a.background === b.background;

function trimEnd(flow: TextMeasure, line: Placed[]): void {
	while (line.length) {
		const last = line[line.length - 1]!;
		if (last.item.kind !== 'text') return;
		const text = last.item.run.text.trimEnd();
		if (text) {
			if (text !== last.item.run.text) {
				last.item = { kind: 'text', run: { ...last.item.run, text } };
				last.width = flow.measure(last.item.run);
			}
			return;
		}
		line.pop();
	}
}

/** One line as a slice: backgrounds first, then text, decorations, pictures and link areas. */
export function lineSlice(
	line: readonly Placed[],
	x: number,
	size: number,
	background: string,
	marker?: Run & { x?: number },
): Slice {
	let ascent = size * 0.95;
	let descent = size * 0.3;
	for (const { item } of line) {
		if (item.kind === 'text') {
			ascent = Math.max(ascent, item.run.size * 0.95);
			descent = Math.max(descent, item.run.size * 0.3);
		} else ascent = Math.max(ascent, item.height);
	}
	const baseline = ascent;
	const backgrounds: Op[] = [];
	const ops: Op[] = [];
	if (marker)
		ops.push({
			kind: 'text',
			x: marker.x ?? x - INDENT * 0.8,
			y: baseline,
			top: 0,
			bottom: ascent + descent,
			run: marker,
			color: legibleColor(marker.color ?? '000000', background),
		});
	let at = x;
	for (const { item, width } of line) {
		const fill = item.kind === 'text' ? item.run.background : item.background;
		const pad = (item.kind === 'text' ? item.run.backgroundPad : item.pad) ?? 0;
		if (fill && item.kind === 'text') {
			const runSize = item.run.size;
			backgrounds.push({
				kind: 'rect',
				x: at,
				y: baseline - runSize * 0.95 - pad,
				w: width,
				h: runSize * 1.25 + 2 * pad,
				color: fill,
			});
		} else if (fill && item.kind === 'atom' && !item.resource && !item.drawing) {
			backgrounds.push({
				kind: 'rect',
				x: at,
				y: baseline - size * 0.95 - pad,
				w: width,
				h: size * 1.25 + 2 * pad,
				color: fill,
			});
		}
		if (item.kind === 'atom') {
			if (item.resource)
				ops.push({
					kind: 'image',
					x: at,
					y: baseline - item.height,
					w: width,
					h: item.height,
					resource: item.resource,
				});
			if (item.drawing)
				ops.push({
					kind: 'drawing',
					x: at,
					y: baseline - item.height,
					w: width,
					h: item.height,
					drawing: item.drawing,
				});
			at += width;
			continue;
		}
		const run = item.run;
		const color = legibleColor(run.color ?? (run.href ? LINK : '000000'), fill ?? background);
		ops.push({ kind: 'text', x: at, y: baseline, top: 0, bottom: ascent + descent, run, color });
		if (run.underline || run.strike) {
			const y = run.strike ? baseline - run.size * 0.3 : baseline + run.size * 0.12;
			ops.push({ kind: 'rect', x: at, y, w: width, h: Math.max(0.5, run.size / 18), color });
		}
		if (run.href)
			ops.push({ kind: 'link', x: at, y: 0, w: width, h: ascent + descent, uri: run.href });
		at += width;
	}
	return { height: ascent + descent, ops: [...backgrounds, ...ops] };
}

/** The width of a laid-out line. */
export const lineWidth = (line: readonly Placed[]) =>
	line.reduce((sum, { width }) => sum + width, 0);

/** The first `lines` lines of a paragraph in a narrower column, beside a float. */
export interface NarrowLines {
	lines: number;
	x: number;
	width: number;
}

/** A list item's bullet or number: to the left of the text, or to the right of its `edge`. */
function paragraphMarker(flow: TextMeasure, text: string, size: number, edge?: number) {
	if (edge === undefined) return { text, size };
	// "12." reads right to left as a number with its full stop on the left.
	const run: Run = { text: text.replace(/^(\d+)\.$/, '.$1'), size };
	return { ...run, x: edge + INDENT * 0.8 - flow.measure(run) };
}

/** A paragraph's lines, as slices, in the column from `x` of `width`. */
export function paragraphSlices(
	flow: TextMeasure,
	paragraph: EmailParagraph,
	items: readonly Item[],
	x: number,
	width: number,
	size: number,
	background: string,
	narrow?: NarrowLines,
): Slice[] {
	const indent = paragraph.indent * INDENT;
	const columnOf = (line: number) =>
		narrow && line < narrow.lines ? { x: narrow.x, width: narrow.width } : { x, width };
	const availableOf = (line: number) => Math.max(columnOf(line).width - indent, size * 2);
	const bidi = bidiParagraph(flow, items, paragraph.direction);
	const rtl = bidi.direction === 'rtl';
	const lines = items.length
		? breakItems(flow, bidi.items, narrow ? availableOf : availableOf(0))
		: [[]];
	// A line break at the end of a paragraph adds no line, as in a browser.
	if (lines.length > 1 && !lines.at(-1)!.length) lines.pop();
	const marker = paragraph.marker
		? paragraphMarker(flow, paragraph.marker, size, rtl ? x + width - indent : undefined)
		: undefined;
	const align = paragraph.align ?? 'start';
	const atEdge = align === 'right' || (align === 'end' ? !rtl : rtl && align !== 'left');
	return lines.map((broken, index) => {
		const line = bidi.order(broken);
		// In a column narrower than the least line width, text still aligns to the column.
		const free = columnOf(index).width - indent - lineWidth(line);
		const offset = align === 'center' ? free / 2 : atEdge ? free : 0;
		return lineSlice(
			line,
			// A right-to-left paragraph is indented from the right edge.
			columnOf(index).x + (rtl ? 0 : indent) + Math.max(0, offset),
			size,
			background,
			index ? undefined : marker,
		);
	});
}
