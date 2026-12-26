// The direction a cell's text is read in (`alignment/@readingOrder`: 1 is left to right, 2 right to
// left, anything else is Context) and the side it starts at. The two follow different characters,
// measured from the PDFs Excel 16 exports (`reading-order.test.ts` lists the texts). The direction
// of the sheet matters to neither.
import { firstStrongDirection } from '../../text/bidi-levels';
import { needsBidi } from '../../text/bidi-scan';
import { READING_ORDER } from '../model';
import type { CellView, HAlignView } from './types';

const RIGHT = /[\u200f\u202b\u202e]/;
const LEFT = /[\u200e\u202a\u202d]/;
/**
 * What Excel takes for left to right although it has no direction: the ASCII signs up to the slash,
 * the newer currency signs and everything outside the first plane, emoji among it.
 */
const STARTS_LEFT = /[!-/\u20b6-\u20cf\ud800-\udfff]/;

const directionOf = (char: string) =>
	RIGHT.test(char) ? 'rtl' : LEFT.test(char) ? 'ltr' : firstStrongDirection(char);

/**
 * Whether `text` is displayed right to left in a cell with this `readingOrder`. Context looks at one
 * character only, the first that is no space or line break; it decides for all lines of the cell.
 */
export function readsRightToLeft(text: string, readingOrder?: number): boolean {
	if (readingOrder === READING_ORDER.rightToLeft) return true;
	if (readingOrder === READING_ORDER.leftToRight) return false;
	let at = 0;
	while (text[at] === ' ' || text[at] === '\n' || text[at] === '\r') at++;
	return text.charCodeAt(at) >= 0x590 && directionOf(text[at]!) === 'rtl';
}

/** Whether General alignment puts `text` at the right, whatever the cell's reading order is. */
export function startsAtRight(text: string): boolean {
	if (!needsBidi(text)) return false;
	for (let at = 0; at < text.length; at++) {
		const char = text[at]!;
		if (STARTS_LEFT.test(char)) return false;
		const direction = directionOf(char);
		if (direction) return direction === 'rtl';
	}
	return false;
}

/**
 * Whether a filled, justified or distributed text is at the right. A set reading order decides for
 * Fill, and has no say in the other two.
 */
export function spreadsFromRight(text: string, hAlign: HAlignView, readingOrder?: number): boolean {
	if (hAlign === 'justify' || hAlign === 'distributed') return readsRightToLeft(text);
	if (hAlign !== 'fill') return false;
	return readingOrder === READING_ORDER.rightToLeft || readingOrder === READING_ORDER.leftToRight
		? readingOrder === READING_ORDER.rightToLeft
		: startsAtRight(text);
}

/** Whether the lines of a cell start at its right edge. */
export const alignsRight = ({ hAlign, fromRight }: Pick<CellView, 'hAlign' | 'fromRight'>) =>
	hAlign === 'right' || !!fromRight;

/** CSS `text-align-last` of a spread text whose side is not the one its direction starts at. */
export const lastLineSide = ({
	hAlign,
	fromRight,
	rtl,
}: Pick<CellView, 'hAlign' | 'fromRight' | 'rtl'>): 'left' | 'right' | undefined =>
	!!fromRight !== !!rtl && (hAlign === 'justify' || hAlign === 'distributed' || hAlign === 'fill')
		? fromRight
			? 'right'
			: 'left'
		: undefined;
