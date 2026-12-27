// Cell text with right-to-left letters on paper: its direction is resolved over the whole text and
// the lines broken from it are painted in display order. Other text does not come here.
import type { PdfFontSet } from '../../pdf/write';
import { bidiPdfLines } from '../../pdf/bidi-text';
import { textLevels } from '../../text/bidi-pieces';
import { needsBidi } from '../../text/bidi-scan';
import type { CellView } from '../layout/types';

export { pdfLineWidth as cellTextWidth } from '../../pdf/bidi-text';

type Directed = Pick<CellView, 'text' | 'rtl'>;

/** Whether the text is not simply painted from left to right. */
export const isDirected = ({ text, rtl }: Directed): boolean => !!rtl || needsBidi(text);

/** The levels of `text` in a cell read right to left or not. */
export const cellLevels = (text: string, rtl: boolean | undefined): Uint8Array =>
	textLevels(text, rtl ? 'rtl' : 'ltr');

/** Lays out the lines broken from `source`, given in their order. */
export const directedLines = (source: string, rtl: boolean | undefined, fonts: PdfFontSet) =>
	bidiPdfLines(source, rtl ? 'rtl' : 'ltr', fonts);
