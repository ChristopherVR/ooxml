// Excel's tests for whether wrapped text fits on a line, on screen and on the printer (#752).
//
// Measured through Excel's COM object model (`Rows(n).AutoFit`, then `RowHeight`) and its native
// PDF export, with Calibri, Arial and Times New Roman from 6 to 36 pt, columns from 40 to 420
// device pixels and Normal fonts with digits of 8, 11 and 14 px: every one of about 30,000 rows
// follows these rules exactly.
//
// On screen Excel measures the text with the font's whole-pixel advances at the pixel em
// (`Math.round(points * dpi / 72)`), which hinting can make a pixel wider or narrower than the
// design advance. A line of width `w` fits a column of `c` pixels when
//
//   w + 3 <= room   and   w * (4 * mdw + 1) <= 4 * mdw * room,   room = c - 2 * ceil(d / 4)
//
// where `mdw` is the Normal font's maximum digit width (the column-width unit) and `d` the cell
// font's own digit width, both in whole pixels: so Excel keeps a margin that grows by one pixel
// for every `4 * mdw` pixels of text. The printer (600 dpi) keeps a fixed margin instead: a line
// fits when `w <= c - 2 * ceil(d / 4) - 4` in printer pixels, with the advances at the printer's
// whole pixel em.
import type { MeasureText } from './autofit';
import {
	HINTED_ADVANCE_CHANGES,
	HINTED_DESIGN_ADVANCES,
	HINTED_FIRST_EM,
	HINTED_LAST_EM,
} from './hinted-advances.generated';
import type { FontView } from './types';
import { DEFAULT_MAX_DIGIT_WIDTH } from './units';

const FIRST = 32;
const LAST = 126;
const DIGITS = '0123456789';
const PRINT_DPI = 600;
const SCREEN_DPI = 96;

const advanceTables = new Map<string, readonly number[] | null>();

/** The whole-pixel advances of printable ASCII in `font` at pixel em `em`, when measured. */
function hintedAdvances(font: FontView, em: number): readonly number[] | undefined {
	if (font.italic || em < HINTED_FIRST_EM || em > HINTED_LAST_EM) return undefined;
	const family = font.family.trim().toLowerCase();
	const face = font.bold ? 'bold' : 'regular';
	const changes = Object.hasOwn(HINTED_ADVANCE_CHANGES, family)
		? HINTED_ADVANCE_CHANGES[family]?.[face]
		: undefined;
	if (!changes) return undefined;
	const key = `${family}|${face}|${em}`;
	let table = advanceTables.get(key);
	if (table === undefined) {
		const [narrower, wider] = changes[em] ?? ['', ''];
		// The table's own copy of the design advances: the shared lookup would bundle every
		// measured family's table into the PDF export.
		const design = (HINTED_DESIGN_ADVANCES[family]?.[face] ?? '').split(' ').map(Number);
		const advances: number[] = [];
		for (let code = FIRST; code <= LAST; code++) {
			const character = String.fromCharCode(code);
			const unit = design[code - FIRST];
			if (unit === undefined || Number.isNaN(unit)) {
				advances.length = 0;
				break;
			}
			const shift = narrower.includes(character) ? -1 : wider.includes(character) ? 1 : 0;
			advances.push(Math.round((unit / 1000) * em) + shift);
		}
		table = advances.length ? advances : null;
		advanceTables.set(key, table);
	}
	return table ?? undefined;
}

/**
 * The width Excel's screen (96 dpi) measures `text` with: the font's whole-pixel advances at its
 * pixel em, from the measured table where the family has one, else `measure`'s (unhinted) width
 * scaled to that em.
 */
export function screenTextWidth(text: string, font: FontView, measure: MeasureText): number {
	const size = font.sizePx;
	const em = Math.round(size);
	const table = hintedAdvances(font, em);
	if (table) {
		let width = 0;
		for (let index = 0; index < text.length; index++) {
			const advance = table[text.charCodeAt(index) - FIRST];
			if (advance === undefined) {
				width = -1;
				break;
			}
			width += advance;
		}
		if (width >= 0) return width;
	}
	return size > 0 ? (measure(text, font) * em) / font.sizePx : 0;
}

/** Room Excel's cell padding takes from a column for text in a font whose digits are `digit` px. */
const paddingPixels = (digit: number): number => 2 * Math.ceil(digit / 4);

/**
 * Excel's screen wrap rule for one font: `room(column)` is the room for text in a column of
 * `column` pixels, and a line fits when `extent(line) <= room(column)`.
 */
export interface ScreenWrap {
	room(column: number): number;
	extent(text: string): number;
}

/**
 * Excel's screen wrap rule for `font` at 96 dpi, with `mdw` the Normal font's maximum digit width
 * (the unit of the column widths).
 */
export function screenWrap(
	font: FontView,
	measure: MeasureText,
	mdw = DEFAULT_MAX_DIGIT_WIDTH,
): ScreenWrap {
	const width = (text: string) => screenTextWidth(text, font, measure);
	const digit = Math.round(Math.max(...Array.from(DIGITS, width)));
	const padding = paddingPixels(digit);
	const quarters = 4 * Math.max(1, mdw);
	return {
		room: (column) => column - padding,
		extent: (text) => {
			const w = width(text);
			return Math.max(w + 3, (w * (quarters + 1)) / quarters);
		},
	};
}

/** The widest digit of `font` as `measure` measures it, in CSS pixels at the font's size. */
export const digitPixels = (font: FontView, measure: MeasureText): number =>
	Math.max(...Array.from(DIGITS, (digit) => measure(digit, font)));

/**
 * The width Excel's printed (600 dpi) wrap leaves for text in a printed column of `column` CSS
 * pixels, for text measured at the font's own size in CSS pixels (`font.sizePx`), with `digit`
 * the font's widest digit in the same unit. Excel measures at the printer's whole pixel em, so
 * the room is scaled by the ratio of the font size to that em.
 */
export function printWrapWidth(column: number, font: FontView, digit: number): number {
	const scale = PRINT_DPI / SCREEN_DPI;
	const size = font.sizePx * scale;
	const em = Math.round(size);
	if (!(em > 0)) return column;
	const printerDigit = Math.round((digit * em) / font.sizePx);
	const room = column * scale - paddingPixels(printerDigit) - 4;
	return (room / scale) * (size / em);
}
