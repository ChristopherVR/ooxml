// The direction a cell's text is read in (`alignment/@readingOrder`): 1 is left to right, 2 right
// to left, and anything else follows the text, as Excel documents its Context setting: a text
// whose first letter is of a right-to-left script is read right to left. The direction of the
// sheet does not matter. General text is aligned to the side it starts at.
import { firstStrongDirection } from '../../text/bidi-levels';
import { needsBidi } from '../../text/bidi-scan';
import type { CellView } from './types';

export const LEFT_TO_RIGHT = 1;
export const RIGHT_TO_LEFT = 2;

/** Whether `text` is read right to left in a cell with this `readingOrder`. */
export function readsRightToLeft(text: string, readingOrder?: number): boolean {
	if (readingOrder === LEFT_TO_RIGHT || readingOrder === RIGHT_TO_LEFT)
		return readingOrder === RIGHT_TO_LEFT;
	return needsBidi(text) && firstStrongDirection(text) === 'rtl';
}

/** Whether the lines of a cell start at its right edge. */
export const alignsRight = ({ hAlign, rtl }: Pick<CellView, 'hAlign' | 'rtl'>): boolean =>
	hAlign === 'right' ||
	(!!rtl && (hAlign === 'justify' || hAlign === 'distributed' || hAlign === 'fill'));
