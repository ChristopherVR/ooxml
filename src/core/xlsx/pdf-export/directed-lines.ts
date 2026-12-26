// Cell text with right-to-left letters on paper: its direction is resolved over the whole text and
// the lines broken from it are painted in display order. Other text does not come here.
import { staticPdfText, type PdfFontSet } from '../../pdf/write';
import { bidiPdfText } from '../../pdf/bidi-text';
import type { StaticPdfTextStyle } from '../../pdf/write/pdf-static-text';
import { textLevels } from '../../text/bidi-runs';
import { needsBidi } from '../../text/bidi-scan';
import type { CellView } from '../layout/types';

type Directed = Pick<CellView, 'text' | 'rtl'>;

/** Whether the text is not simply painted from left to right. */
export const isDirected = ({ text, rtl }: Directed): boolean => !!rtl || needsBidi(text);

/** The levels of `text` in a cell read right to left or not. */
export const cellLevels = (text: string, rtl: boolean | undefined): Uint8Array =>
	textLevels(text, rtl ? 'rtl' : 'ltr');

/** The painted width of a line, with its Arabic letters joined. */
export function cellTextWidth(text: string, style: StaticPdfTextStyle, fonts: PdfFontSet): number {
	return needsBidi(text)
		? bidiPdfText({ text, at: 0 }, style, fonts, cellLevels(text, false)).width
		: staticPdfText(text, style, fonts).width;
}

/** Lays out the lines broken from `source`, given in their order. */
export function directedLines(
	source: string,
	rtl: boolean | undefined,
	fonts: PdfFontSet,
): (line: string, style: StaticPdfTextStyle) => ReturnType<typeof bidiPdfText> {
	const levels = cellLevels(source, rtl);
	let from = 0;
	return (text, style) => {
		const at = Math.max(from, source.indexOf(text, from));
		from = at + text.length;
		return bidiPdfText({ text, at }, style, fonts, levels);
	};
}
