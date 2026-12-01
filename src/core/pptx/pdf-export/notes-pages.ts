import {
	PdfVectorPage,
	parseColor,
	staticPdfText,
	wrapPdfText,
	type PdfFontSet,
} from '../../pdf/write';
import type { PptxNotesMaster, PptxSlide } from '../core/types';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import {
	PDF_SLIDE_MARGIN,
	POINTS_PER_PIXEL,
	notesPlaceholderBox,
	type SlideBox,
} from './page-layout';

interface PaintNotesOptions {
	page: PdfVectorPage;
	slideBox: SlideBox;
	slide: PptxSlide;
	master: PptxNotesMaster | undefined;
	fonts: PdfFontSet;
	onMissingGlyphs: () => void;
}

/** Place selectable speaker notes in the authored master body, preserving overflow pages. */
export function paintPptxPdfNotes({
	page,
	slideBox,
	slide,
	master,
	fonts,
	onMissingGlyphs,
}: PaintNotesOptions): PdfVectorPage[] {
	if (!slide.notes) return [];
	const continuations: PdfVectorPage[] = [];
	const frame = notesPlaceholderBox(master, 'body', slide);
	const body = master?.elements?.find(
		(element) => element.placeholderType?.toLowerCase() === 'body',
	);
	const local = slide.notesShapes?.find(
		(element) => element.placeholderType?.toLowerCase() === 'body',
	);
	const textStyle =
		body && (body.type === 'text' || body.type === 'shape') ? body.textStyle : undefined;
	const localStyle =
		local?.type === 'text' || local?.type === 'shape' ? local.textStyle : undefined;
	const level = master?.notesStyle?.[0] ?? master?.notesStyle?.[-1];
	const fontSize = level?.fontSize;
	const size =
		fontSize !== undefined && Number.isFinite(fontSize) && fontSize > 0
			? fontSize * POINTS_PER_PIXEL
			: frame
				? 12
				: 11;
	const style = {
		family: level?.resolvedFontFamily ?? level?.fontFamily ?? textStyle?.fontFamily ?? 'Calibri',
		size,
		...(level?.bold && { bold: true }),
		...(level?.italic && { italic: true }),
	};
	const color = parseColor(level?.color ?? textStyle?.color);
	const left = (localStyle?.bodyInsetLeft ?? textStyle?.bodyInsetLeft ?? 0) * POINTS_PER_PIXEL;
	const right = (localStyle?.bodyInsetRight ?? textStyle?.bodyInsetRight ?? 0) * POINTS_PER_PIXEL;
	const top = (localStyle?.bodyInsetTop ?? textStyle?.bodyInsetTop ?? 0) * POINTS_PER_PIXEL;
	const bottom =
		(localStyle?.bodyInsetBottom ?? textStyle?.bodyInsetBottom ?? 0) * POINTS_PER_PIXEL;
	const x = frame ? frame.x + left : PDF_SLIDE_MARGIN;
	const width = Math.max(1, frame ? frame.width - left - right : page.width - 2 * PDF_SLIDE_MARGIN);
	const lines = wrapPdfText(slide.notes, width, (text) => staticPdfText(text, style, fonts).width);
	const pitch = frame ? size * POWERPOINT_SINGLE_LINE_PITCH : 15;
	let y = frame ? frame.y + top + size : slideBox.y + slideBox.height + 24;
	let lastBaseline = frame
		? Math.min(frame.y + frame.height - bottom, page.height)
		: page.height - PDF_SLIDE_MARGIN;
	let sheet = page;
	for (const line of lines) {
		if (y > lastBaseline) {
			sheet = new PdfVectorPage(page.width, page.height);
			sheet.concat([1, 0, 0, -1, 0, sheet.height]);
			continuations.push(sheet);
			y = PDF_SLIDE_MARGIN + size;
			lastBaseline = sheet.height - PDF_SLIDE_MARGIN;
		}
		if (color) sheet.fillColor(color.r, color.g, color.b);
		const text = staticPdfText(line, style, fonts);
		text.paint(sheet, x, y);
		if (text.missingGlyphs) onMissingGlyphs();
		y += pitch;
	}
	return continuations;
}
