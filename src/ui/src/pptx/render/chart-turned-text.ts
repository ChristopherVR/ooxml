/**
 * chart-turned-text.ts: a short chart text (a title or a tick label) laid out
 * for a custom angle or text direction (`a:bodyPr/@rot`, `@vert`): the lines or
 * stacked letters, and the upright box around them once they are turned.
 *
 * @module chart-turned-text
 */
import { turnedBoxSize } from 'ooxml-core/chart';
import type { ChartTextOrientation } from 'ooxml-core/chart';

import type { SvgText } from './chart-svg-primitives';
import { estimateTextWidth, wrapTextByEstimatedWidth } from './text-wrap-estimate';

/** Line box height as a fraction of the font size. */
const LINE_HEIGHT = 1.2;
/** From the middle of a line box down to its baseline, as a fraction of the font size. */
const MIDDLE_TO_BASELINE = 0.35;
/** The most letters stacked text draws; each is a text node of its own. */
const MAX_STACKED_LETTERS = 120;

const r2 = (value: number): number => Math.round(value * 100) / 100;

/** Position and text of one drawn line or letter. */
export type TurnedTextNode = Pick<
	SvgText,
	'kind' | 'x' | 'y' | 'text' | 'fontSize' | 'textAnchor' | 'transform'
>;

export interface TurnedTextBlock {
	/** The upright box around the turned text. */
	width: number;
	height: number;
	/** The text nodes with the middle of that box at (`cx`, `cy`). */
	at: (cx: number, cy: number) => TurnedTextNode[];
}

/** `text` cut to `maxWidth` with an ellipsis. */
export function fitTextToWidth(text: string, maxWidth: number, fontSize: number): string {
	if (estimateTextWidth(text, fontSize) <= maxWidth) {
		return text;
	}
	const room = maxWidth - fontSize;
	let used = 0;
	let out = '';
	for (const glyph of text) {
		used += estimateTextWidth(glyph, fontSize);
		if (used > room) {
			break;
		}
		out += glyph;
	}
	return `${out.trimEnd()}…`;
}

/** The letters of `text`, one column per `room` of height; a long text ends in an ellipsis. */
export function stackedLetterColumns(text: string, room: number, fontSize: number): string[][] {
	const letters = Array.from(
		new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(
			// A grapheme can hold several code units, so this only bounds the work.
			text.slice(0, MAX_STACKED_LETTERS * 8),
		),
		(part) => part.segment,
	);
	if (letters.length > MAX_STACKED_LETTERS) {
		letters.splice(MAX_STACKED_LETTERS - 1, letters.length, '…');
	}
	const perColumn = Math.max(1, Math.floor(room / (fontSize * LINE_HEIGHT)));
	const columns: string[][] = [];
	for (let start = 0; start < letters.length; start += perColumn) {
		columns.push(letters.slice(start, start + perColumn));
	}
	return columns;
}

/**
 * Lay `text` out for `orientation`, broken so that no line (or column of
 * letters) is longer than `room`. `Infinity` keeps it on one line.
 */
export function turnedTextBlock(
	text: string,
	fontSize: number,
	orientation: ChartTextOrientation,
	room = Infinity,
): TurnedTextBlock {
	const { angle, stacked } = orientation;
	const lineHeight = fontSize * LINE_HEIGHT;
	const cells: Array<{ text: string; dx: number; dy: number }> = [];
	let width: number;
	let height: number;
	if (stacked) {
		const columns = stackedLetterColumns(text, room, fontSize);
		if (stacked === 'rtl') {
			columns.reverse();
		}
		width = columns.length * lineHeight;
		height = Math.max(0, ...columns.map((column) => column.length)) * lineHeight;
		columns.forEach((column, c) => {
			column.forEach((letter, row) => {
				if (letter.trim()) {
					cells.push({
						text: letter,
						dx: (c + 0.5) * lineHeight - width / 2,
						dy: (row + 0.5) * lineHeight - height / 2,
					});
				}
			});
		});
	} else {
		const lines = room === Infinity ? [text] : wrapTextByEstimatedWidth(text, room, fontSize);
		width = Math.max(0, ...lines.map((line) => estimateTextWidth(line, fontSize)));
		height = lines.length * lineHeight;
		lines.forEach((line, row) => {
			cells.push({ text: line, dx: 0, dy: (row + 0.5) * lineHeight - height / 2 });
		});
	}
	return {
		...turnedBoxSize(width, height, angle),
		at: (cx, cy) =>
			cells.map((cell) => ({
				kind: 'text',
				x: r2(cx + cell.dx),
				y: r2(cy + cell.dy + fontSize * MIDDLE_TO_BASELINE),
				text: cell.text,
				fontSize,
				textAnchor: 'middle',
				...(angle ? { transform: `rotate(${r2(angle)}, ${r2(cx)}, ${r2(cy)})` } : {}),
			})),
	};
}
