// Text whose letters stay upright and run down (`vert="wordArtVert"`): one column per line, and a
// new column where a line is longer than the room.
import { graphemesOf } from '../../text/graphemes';
import type { ChartTextOrientation } from '../text-orientation';
import type { ChartLayoutRect } from '../manual-layout';
import { chartAreaRect, chartTextAttributes } from './chart-svg-appearance';
import { chartFontMetrics, chartTextWidth, type ChartSvgOptions } from './chart-svg-text-metrics';
import { chartTitleLines } from './chart-svg-title-text';
import { text } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';

const PADDING = 4;

type TextAttributes = NonNullable<Parameters<typeof text>[3]>;
type Direction = NonNullable<ChartTextOrientation['stacked']>;

interface Letter {
	content: string;
	attrs: TextAttributes;
	width: number;
	ascent: number;
	height: number;
}

export interface StackedText {
	markup: string;
	width: number;
	height: number;
}

/** The letters of `lines`, from the top left corner of their padded box. */
export function chartStackedTextSvg(
	lines: readonly (readonly { text: string; attrs: TextAttributes }[])[],
	room: number,
	options: ChartSvgOptions,
	direction: Direction,
	padding = PADDING,
): StackedText | undefined {
	const columns: Letter[][] = [];
	for (const line of lines) {
		let column: Letter[] = [];
		let used = 2 * padding;
		columns.push(column);
		for (const { text: content, attrs } of line) {
			const size = attrs.size ?? 10;
			const font = chartFontMetrics(attrs, options);
			const ascent = font?.ascent ?? size * 0.95;
			const height = font ? font.ascent + font.descent : size * 1.22;
			for (const letter of graphemesOf(content)) {
				if (used + height > room && column.length) {
					column = [];
					used = 2 * padding;
					columns.push(column);
				}
				// A space at the top of a continued column would only push its letters down.
				if (!column.length && !letter.trim()) continue;
				used += height;
				column.push({
					content: letter,
					attrs,
					width: chartTextWidth(letter, attrs, options),
					ascent,
					height,
				});
			}
		}
	}
	const drawn = columns.filter((column) => column.length);
	if (!drawn.length) return undefined;
	if (direction === 'rtl') drawn.reverse();
	const widths = drawn.map((column) => Math.max(...column.map((letter) => letter.width)));
	const heights = drawn.map((column) => column.reduce((sum, letter) => sum + letter.height, 0));
	const tallest = Math.max(...heights);
	const out: string[] = [];
	let x = padding;
	drawn.forEach((column, index) => {
		const width = widths[index]!;
		let y = padding + (tallest - heights[index]!) / 2;
		for (const letter of column) {
			out.push(
				text(x + width / 2, y + letter.ascent, letter.content, {
					...letter.attrs,
					anchor: 'middle',
				}),
			);
			y += letter.height;
		}
		x += width + padding;
	});
	return { markup: out.join(''), width: x, height: tallest + 2 * padding };
}

/** A stacked title over its own fill and outline. */
export function chartStackedTitleSvg(
	model: Pick<ChartViewModel, 'title' | 'titleText' | 'appearance'>,
	room: number,
	options: ChartSvgOptions,
	part: 'title' | 'axisTitle',
	direction: Direction,
): { markup: string; bounds: ChartLayoutRect } | undefined {
	const size = chartTextAttributes(model, part, part === 'axisTitle' ? 12 : 14).size;
	const letters = chartStackedTextSvg(
		chartTitleLines(model, part).map((line) =>
			line.runs.map((run) => ({
				text: run.text,
				attrs: chartTextAttributes({ appearance: { [part]: run.appearance } }, part, size),
			})),
		),
		room,
		options,
		direction,
	);
	if (!letters) return undefined;
	const { width, height } = letters;
	return {
		markup: chartAreaRect(model, part, { x: 0, y: 0, w: width, h: height }) + letters.markup,
		bounds: { x: 0, y: 0, width, height },
	};
}
