// Its own module: loaded on demand by the exports that meet East Asian vertical or stacked text.
import { needsBidi } from '../../text/bidi-scan';
import { isEastAsianChar } from '../../text/east-asian';
import { graphemesOf } from '../../text/graphemes';
import type { TextSegment, TextStyle } from '../core/types/text';
import { isVerticalForm, verticalCell, type VerticalCell } from './svg-vertical-glyphs';
import type { SvgPlacedLine } from './svg-placed-line';
import { usesSvgVerticalText, type SvgTextSegment } from './svg-text-runs';
import {
	flowLines,
	lineMetrics,
	type placeSvgTextLines,
	type SvgTextGeometry,
	type SvgTextMeasurer,
} from './svg-text-lines';
import { svgAttributes as attrs } from './svg-xml';

/**
 * Text whose characters stand upright in columns: `eaVert` and `mongolianVert`, which turn only the
 * Latin letters, and the stacked `wordArtVert` and `wordArtVertRtl`. Lines are laid out in the frame
 * `vert` text is drawn in, turned a quarter clockwise: along a line is down the slide, and across it
 * runs from the right edge to the left. What PowerPoint does was measured
 * (`pdf-export/__fixtures__/vertical-text/README.md`).
 */

type Direction = NonNullable<TextStyle['textDirection']>;
type DrawRuns = (
	runs: readonly TextSegment[],
	x: number,
	anchor: string,
	baseline: number,
	rtl: boolean,
) => string;

interface LineTools {
	fontFamily: string;
	/** The width of a run along the line. */
	measure: (run: TextSegment) => number;
	drawRuns: DrawRuns;
	placed?: ((line: SvgPlacedLine, widths: readonly number[], draw: DrawRuns) => string) | undefined;
	/** The line runs from right to left and the reader orders its words. */
	rtl: boolean;
	/** The colour of a run that is a link and names no colour of its own. */
	linkColor: (style: TextStyle) => string | undefined;
}

export interface SvgVerticalLayout {
	/** Stacked: the text follows its bullet directly, not from a tab stop. */
	stacked: boolean;
	measure: SvgTextMeasurer | undefined;
	pitch: SvgTextGeometry['pitch'];
	place: typeof placeSvgTextLines;
	draw: (line: SvgPlacedLine, tools: LineTools) => string;
}

/** The share of a narrowed line space taken off before the line; the rest is taken off after it. */
const NARROWED_BEFORE = 0.75;

/** Where each line's centre lies across the frame. `flipped` lines follow each other to the right. */
const placeLines =
	(flipped: boolean): typeof placeSvgTextLines =>
	(lines, geometry) => {
		const metrics = lineMetrics(lines, geometry);
		const { bodyStyle, boxHeight, columns = 1 } = geometry;
		const { bodyInsetTop = 0, bodyInsetBottom = 0, vAlign } = bodyStyle ?? {};
		const room = boxHeight - bodyInsetTop - bodyInsetBottom;
		const { places, tallest } = flowLines(metrics, room, columns);
		const start =
			(flipped ? bodyInsetBottom : bodyInsetTop) +
			(room - tallest) * (vAlign === 'bottom' ? 1 : vAlign === 'middle' ? 0.5 : 0);
		let y = start;
		let current = 0;
		return metrics.map((line, index) => {
			const { natural, pitch, height, spaceBefore, spaceAfter, paragraphBefore } = line;
			const column = places[index] ?? 0;
			// Lines that go to the right keep the space after them on their left, and the other way round.
			const lead = flipped ? spaceAfter : spaceBefore;
			if (column !== current) y = start - (flipped ? spaceAfter : paragraphBefore);
			current = column;
			const extra = pitch - natural;
			const shift = flipped
				? extra < 0 && index < metrics.length - 1
					? extra * (1 - NARROWED_BEFORE)
					: 0
				: extra * (extra < 0 ? NARROWED_BEFORE : 1);
			const centre = y + lead + natural / 2 + shift;
			y += height;
			return { baseline: flipped ? boxHeight - centre : centre, column };
		});
	};

const cellOf = (run: TextSegment, fontSize: number, fontFamily: string): VerticalCell =>
	verticalCell(
		run.style.fontFamily ?? fontFamily,
		run.style.fontSize ?? fontSize,
		isEastAsianChar(run.text.trim()),
	);

/** A stacked column is as wide as the highest cell in it, the paragraph mark's included. */
const stackedPitch: SvgTextGeometry['pitch'] = (lines, index, { defaultFontSize, ...geometry }) => {
	const family = geometry.defaultFontFamily ?? 'Arial';
	const line = lines[index];
	const next = lines[index + 1];
	const { runs, spacing } = Array.isArray(line) || !line ? { runs: line ?? [] } : line;
	let widest = 0;
	for (const run of runs)
		if (run.text && ![...run.text].every((character) => isVerticalForm(character, true)))
			widest = Math.max(widest, cellOf(run, defaultFontSize, family).height);
	const ends = !next || Array.isArray(next) || next.spacing.paragraph !== spacing?.paragraph;
	if (widest && !ends) return widest;
	// The mark takes the Latin font and the size of the text before it.
	const last = runs.at(-1)?.style;
	const mark = verticalCell(
		last?.authoredRunStyle?.fontFamily ?? last?.inheritedRunStyle?.fontFamily ?? family,
		last ? (last.fontSize ?? defaultFontSize) : (spacing?.emptyLineSize ?? defaultFontSize),
	);
	return Math.max(widest, mark.height);
};

/** The height of a character's cell in a stack. */
const stackedMeasure: SvgTextMeasurer = (text, { family, size }) => {
	let length = 0;
	for (const character of graphemesOf(text))
		length += isVerticalForm(character, true)
			? size
			: verticalCell(family, size, isEastAsianChar(character)).height;
	return length;
};

/** Where PowerPoint puts the lines that cross upright characters, in em left of the column centre. */
const UNDERLINE = 0.474;
const STACKED_UNDERLINE = 0.627;
const STRIKE = 0.03;
const LINE_WIDTH = 0.048;

interface Piece {
	turned: boolean;
	text: string;
	start: number;
	cells: { text: string; x: number; y: number }[];
}

/** Splits a run into what is turned with the line and what stands upright, each in its place. */
function piecesOf(
	run: TextSegment,
	start: number,
	stacked: boolean,
	fontSize: number,
	{ fontFamily, measure }: LineTools,
): Piece[] {
	const pieces: Piece[] = [];
	const size = run.style.fontSize ?? fontSize;
	const family = run.style.fontFamily ?? fontFamily;
	const raised = -((run as SvgTextSegment).baselineShift ?? 0);
	let along = start;
	for (const text of graphemesOf(run.text)) {
		const eastAsian = isEastAsianChar(text);
		const form = isVerticalForm(text, stacked);
		const turned = form === 'turned' || (!stacked && !eastAsian);
		let piece = pieces.at(-1);
		if (piece?.turned !== turned) {
			piece = { turned, text: '', start: along, cells: [] };
			pieces.push(piece);
		}
		piece.text += text;
		if (!turned && text.trim()) {
			const cell = verticalCell(family, size, eastAsian);
			const alone = stacked && !form;
			piece.cells.push({
				text,
				x: +(raised + (alone ? 0 : cell.across(text))).toFixed(3),
				y: +(along - piece.start + (alone ? cell.baseline : cell.along(text))).toFixed(3),
			});
		}
		along += measure({ ...run, text });
	}
	return pieces;
}

/** A line of upright and turned characters. `line.baseline` is the centre of its column. */
const drawLine =
	(stacked: boolean): SvgVerticalLayout['draw'] =>
	(line, tools) => {
		const { runs, anchor, baseline: centre, fontSize, color } = line;
		const { fontFamily, measure, drawRuns, placed, linkColor, rtl } = tools;
		const widths = runs.map(measure);
		const total = widths.reduce((sum, width) => sum + width, 0);
		const from = line.x - (anchor === 'middle' ? total / 2 : anchor === 'end' ? total : 0);
		const band = Math.max(
			...runs.map((run) => {
				const cell = cellOf(run, fontSize, fontFamily);
				return stacked ? cell.height : cell.band;
			}),
		);
		// Without upright characters the reader can order words of both directions, as in `vert` text.
		if (
			!stacked &&
			runs.every(
				(run) =>
					!(run as SvgTextSegment).drawing &&
					![...run.text].some((text) => isEastAsianChar(text) || isVerticalForm(text, false)),
			) &&
			runs.some(({ text }) => line.rtl || needsBidi(text))
		) {
			const middle = Math.max(...runs.map((run) => cellOf(run, fontSize, fontFamily).middle));
			const whole = { ...line, baseline: centre + middle, rtl };
			return placed && runs.some(({ style }) => style.highlightColor)
				? placed(whole, runs.map(measure), drawRuns)
				: drawRuns(runs, line.x, anchor, whole.baseline, rtl);
		}
		const behind: string[] = [];
		const front: string[] = [];
		let before = 0;
		for (const [index, run] of runs.entries()) {
			const width = widths[index] ?? 0;
			const start = line.rtl ? from + total - before - width : from + before;
			before += width;
			const { style } = run;
			const size = style.fontSize ?? fontSize;
			const across = centre + cellOf(run, fontSize, fontFamily).middle;
			if ((run as SvgTextSegment).drawing) {
				front.push(
					placed?.(
						{ ...line, runs: [run], x: start, anchor: 'start', baseline: across },
						[width],
						drawRuns,
					) ?? '',
				);
				continue;
			}
			if (!run.text) continue;
			const bar = (y: number, height: number, fill: string | undefined) =>
				`<rect${attrs({ x: +start.toFixed(3), y: +y.toFixed(3), width: +width.toFixed(3), height: +height.toFixed(3), fill })}/>`;
			if (style.highlightColor) behind.push(bar(centre - band / 2, band, style.highlightColor));
			const pieces = piecesOf(run, start, stacked, fontSize, tools);
			const upright = pieces.some(({ turned }) => !turned);
			const link = linkColor(style);
			const ink = link ?? style.color ?? color;
			const thickness = LINE_WIDTH * size;
			if (upright && (style.underline || link))
				front.push(
					bar(
						centre + (stacked ? STACKED_UNDERLINE : UNDERLINE) * size - thickness / 2,
						thickness,
						ink,
					),
				);
			if (upright && !stacked && style.strikethrough)
				front.push(bar(centre + STRIKE * size - thickness / 2, thickness, ink));
			const plain: TextSegment = upright
				? {
						...run,
						style: {
							...style,
							color: ink,
							underline: false,
							...(!stacked && { strikethrough: false }),
							characterSpacing: 0,
						},
					}
				: run;
			for (const piece of pieces) {
				if (piece.turned) {
					const spaced = { ...plain, text: piece.text };
					spaced.style = { ...plain.style, characterSpacing: style.characterSpacing ?? 0 };
					front.push(drawRuns([spaced], piece.start, 'start', across, false));
				} else if (piece.cells.length) {
					const cells: SvgTextSegment = {
						...plain,
						text: piece.text,
						baselineShift: 0,
						cells: piece.cells,
					};
					front.push(
						`<g${attrs({ transform: `translate(${+piece.start.toFixed(3)} ${+centre.toFixed(3)}) rotate(-90)` })}>${drawRuns([cells], 0, 'middle', 0, false)}</g>`,
					);
				}
			}
		}
		return behind.join('') + front.join('');
	};

/** How text in `direction` is laid out, or `undefined` for text that is horizontal or only turned. */
export function svgVerticalText(
	direction: Direction | undefined,
	measure: SvgTextMeasurer | undefined,
): SvgVerticalLayout | undefined {
	if (!usesSvgVerticalText(direction)) return undefined;
	const stacked = direction!.startsWith('word');
	return {
		stacked,
		measure: stacked ? stackedMeasure : measure,
		pitch: stacked ? stackedPitch : undefined,
		place: placeLines(direction === 'mongolianVert' || direction === 'wordArtVert'),
		draw: drawLine(stacked),
	};
}

export type SvgVerticalText = typeof svgVerticalText;
