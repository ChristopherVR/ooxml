import { staticPdfText, type StaticPdfTextStyle } from '../../pdf/write';
import { needsBidi } from '../../text/bidi-scan';
import type { PdfFontSet } from 'ooxml-core/pdf/write';

let loaded: typeof import('./directed') | undefined;

/** The code for right-to-left text, once some was met. It leaves other text as it is. */
export const directions = () => loaded;

/** Loads that code when `text`, or a paragraph that runs from right to left, needs it. */
export async function loadDirections(text: string, rtl = false): Promise<void> {
	if (rtl || needsBidi(text)) loaded ??= await import('./directed');
}

/** The painted width of a line. */
export const lineWidth = (text: string, style: StaticPdfTextStyle, fonts: PdfFontSet): number =>
	(loaded?.pdfLineWidth ?? staticWidth)(text, style, fonts);

const staticWidth: typeof lineWidth = (text, style, fonts) =>
	staticPdfText(text, style, fonts).width;

/** `draw`, once more with that code when the drawing turns out to have right-to-left text. */
export async function drawDirected(draw: () => string): Promise<string> {
	const markup = draw();
	if (loaded) return markup;
	await loadDirections(markup, markup.includes('direction="rtl"'));
	return loaded ? draw() : markup;
}

/** What `writePptxPdfOutline` needs before it writes `slides`: the code for right-to-left text. */
export const preparePptxPdfOutline = (
	slides: Iterable<{ title: string; body: readonly { text: string }[] }>,
): Promise<void> => loadDirections(JSON.stringify([...slides]));
