import { PdfVectorPage as NotesPage, parseColor, staticPdfText } from '../../pdf/write';
// Public types from the entry, as in write-pages.ts: the declaration bundle keeps them as imports, so
// the pages and fonts a host passes in are the same types as its own.
import type { PdfFontSet, PdfStructElement, PdfVectorPage } from 'ooxml-core/pdf/write';
import type { PptxNotesMaster, PptxSlide, TextSegment } from '../core/types';
import { isParagraphSeparatorSegment } from '../core/utils/text-segment-paragraph-break';
import { svgTextLines } from '../converter/svg-text-lines';
import { svgBulletSegments } from '../converter/svg-bullet-markers';
import { svgEquationSegments, type SvgTextSegment } from '../converter/svg-text-runs';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import { directions, lineWidth } from './directions';
import {
	notesEquationDrawing,
	paintNotesEquation,
	type PdfNotesEquations,
} from './notes-equations';
import {
	PDF_SLIDE_MARGIN,
	POINTS_PER_PIXEL,
	notesPlaceholderBox,
	type SlideBox,
} from './page-layout';

export { readPptxPdfNotesEquations } from './notes-equations';

interface PaintNotesOptions {
	page: PdfVectorPage;
	slideBox: SlideBox;
	slide: Pick<PptxSlide, 'notes' | 'notesSegments' | 'notesShapes'>;
	master: PptxNotesMaster | undefined;
	fonts: PdfFontSet;
	/** From `readPptxPdfNotesEquations`; an equation that is not there prints its stand-in text. */
	equations?: PdfNotesEquations | undefined;
	onMissingGlyphs: () => void;
	section?: PdfStructElement | undefined;
}

/** The runs of each paragraph; a line break inside one (`a:br`) stays in it. */
function paragraphsOf(segments: readonly TextSegment[]): TextSegment[][] {
	let last: TextSegment[] = [];
	const paragraphs = [last];
	for (const segment of segments) {
		const parts = segment.isLineBreak
			? [segment.text]
			: isParagraphSeparatorSegment(segment)
				? ['', '']
				: segment.text.split(/\r\n|[\r\n]/u);
		for (const [index, text] of parts.entries()) {
			if (index) paragraphs.push((last = []));
			if (text || segment.isLineBreak) last.push({ ...segment, text });
		}
	}
	return paragraphs;
}

/** Place selectable speaker notes in the authored master body, preserving overflow pages. */
export function paintPptxPdfNotes({
	page,
	slideBox,
	slide,
	master,
	fonts,
	equations,
	onMissingGlyphs,
	section,
}: PaintNotesOptions): PdfVectorPage[] {
	const richNotes = slide.notesSegments
		?.map((segment) => segment.text)
		.join('')
		.trim();
	const notes = slide.notes ?? richNotes;
	if (!notes) return [];
	const directed = directions();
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
	const levelStyleFor = (lvl: number | undefined) =>
		(lvl !== undefined ? master?.notesStyle?.[lvl] : undefined) ??
		master?.notesStyle?.[0] ??
		master?.notesStyle?.[-1];
	const level = levelStyleFor(0);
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
	const segments =
		richNotes === notes.trim() && slide.notesSegments?.length
			? slide.notesSegments.map((segment) => {
					const segLevel = levelStyleFor(segment.paragraphLevel);
					const segSize =
						segment.style.fontSize && segment.style.fontSize > 0
							? segment.style.fontSize * POINTS_PER_PIXEL
							: segLevel?.fontSize && segLevel.fontSize > 0
								? segLevel.fontSize * POINTS_PER_PIXEL
								: size;
					const segAlign =
						segment.style.align ??
						(segLevel?.alignment === 'left' ||
						segLevel?.alignment === 'center' ||
						segLevel?.alignment === 'right' ||
						segLevel?.alignment === 'justify'
							? segLevel.alignment
							: undefined);
					return {
						...segment,
						style: {
							...segment.style,
							fontFamily:
								segment.style.fontFamily ??
								segLevel?.resolvedFontFamily ??
								segLevel?.fontFamily ??
								style.family,
							...(segment.style.color || segLevel?.color
								? { color: segment.style.color ?? segLevel?.color }
								: {}),
							...(segAlign ? { align: segAlign } : {}),
							fontSize: segSize,
							bold: segment.style.bold ?? segLevel?.bold ?? style.bold,
							italic: segment.style.italic ?? segLevel?.italic ?? style.italic,
						},
					};
				})
			: [{ text: notes, style: { bold: style.bold, italic: style.italic } }];
	const paragraphs = paragraphsOf(
		svgEquationSegments(svgBulletSegments(segments), size, 1, (source, runSize) =>
			notesEquationDrawing(equations, source, runSize),
		),
	);
	const lines = paragraphs.flatMap((segments) => {
		const rtl = segments[0]?.paragraphProperties?.rtl ?? segments[0]?.style.rtl ?? false;
		const lines = svgTextLines(segments, width, size, style.family, (text, font) =>
			lineWidth(text, font, fonts),
		);
		const styles = lines.map((line) => line[0]?.style);
		directed?.markLineDirections(lines, rtl, segments);
		return lines.map((line, index) => ({ line, rtl, paragraph: styles[index] }));
	});
	const layout = lines.map(({ line, rtl, paragraph }) => {
		const lineSize = line.reduce(
			(largest, run) => Math.max(largest, run.style.fontSize ?? size),
			size,
		);
		const exactPitch = paragraph?.lineSpacingExactPt;
		const proportion = paragraph?.lineSpacing ?? 1;
		const pitch =
			exactPitch && exactPitch > 0
				? exactPitch
				: (frame ? lineSize * POWERPOINT_SINGLE_LINE_PITCH : Math.max(15, lineSize)) *
					(Number.isFinite(proportion) && proportion > 0 ? proportion : 1);
		// An equation taller than its line pushes the lines around it apart.
		let over = 0;
		let under = 0;
		for (const { drawing } of line as SvgTextSegment[]) {
			if (!drawing) continue;
			over = Math.max(over, drawing.heightPx - drawing.descentPx - lineSize);
			under = Math.max(under, drawing.descentPx - (pitch - lineSize));
		}
		return { line, rtl, paragraph, ascent: over + lineSize, pitch: over + pitch + under };
	});
	let y = frame ? frame.y + top : slideBox.y + slideBox.height + 24 - size;
	let lastBaseline = frame
		? Math.min(frame.y + frame.height - bottom, page.height)
		: page.height - PDF_SLIDE_MARGIN;
	let sheet = page;
	const anchor = localStyle?.vAlign ?? textStyle?.vAlign;
	if (frame && (anchor === 'middle' || anchor === 'bottom')) {
		const room = Math.max(
			0,
			lastBaseline - y - layout.reduce((total, line) => total + line.pitch, 0),
		);
		y += anchor === 'bottom' ? room : room / 2;
	}
	for (const { line, rtl, paragraph: paraStyle, ascent, pitch } of layout) {
		if (y + ascent > lastBaseline) {
			sheet = new NotesPage(page.width, page.height);
			sheet.concat([1, 0, 0, -1, 0, sheet.height]);
			continuations.push(sheet);
			y = PDF_SLIDE_MARGIN;
			lastBaseline = sheet.height - PDF_SLIDE_MARGIN;
		}
		const pieces = directed?.displayOrder(line, rtl) ?? line.map((run) => ({ run, rtl: false }));
		const runs = pieces.map(({ run, rtl }) => ({
			drawing: (run as SvgTextSegment).drawing,
			equation: run.equationXml && equations?.get(run.equationXml),
			text: (directed?.pdfTextPiece ?? staticPdfText)(
				(run as SvgTextSegment).drawing ? '' : run.text,
				{
					family: run.style.fontFamily ?? style.family,
					size: run.style.fontSize ?? size,
					...(run.style.bold && { bold: true }),
					...(run.style.italic && { italic: true }),
				},
				fonts,
				rtl,
			),
			size: run.style.fontSize ?? size,
			underline: Boolean(run.style.underline),
			strikethrough: Boolean(run.style.strikethrough),
			color: parseColor(run.style.color) ?? color,
		}));
		const textWidth = runs.reduce(
			(total, run) => total + (run.drawing?.widthPx ?? run.text.width),
			0,
		);
		const align = paraStyle?.align ?? level?.alignment ?? (rtl ? 'right' : undefined);
		const marginLeft =
			paraStyle?.paragraphMarginLeft !== undefined && Number.isFinite(paraStyle.paragraphMarginLeft)
				? Math.max(0, paraStyle.paragraphMarginLeft * POINTS_PER_PIXEL)
				: 0;
		const availWidth = Math.max(1, width - marginLeft);
		let cursor =
			x +
			// Right-to-left text keeps its margin on the right.
			(rtl ? 0 : marginLeft) +
			(align === 'right'
				? availWidth - textWidth
				: align === 'center'
					? (availWidth - textWidth) / 2
					: 0);
		const baseline = y + ascent;
		section?.kids.push({ type: 'P', kids: [{ page: sheet, mcid: sheet.beginMarked('P') }] });
		for (const run of runs) {
			const r = run.color?.r ?? 0;
			const g = run.color?.g ?? 0;
			const b = run.color?.b ?? 0;
			if (run.drawing && run.equation) {
				const ink = `rgb(${[r, g, b].map((part) => Math.round(part * 255)).join(',')})`;
				paintNotesEquation(sheet, run.equation, run.drawing, { x: cursor, baseline }, ink, fonts);
				cursor += run.drawing.widthPx;
				continue;
			}
			sheet.fillColor(r, g, b);
			run.text.paint(sheet, cursor, baseline);
			const ruleThickness = Math.max(0.5, run.size * 0.06);
			if (run.underline && run.text.width > 0) {
				sheet.rect(cursor, baseline + run.size * 0.12, run.text.width, ruleThickness);
				sheet.op('f');
			}
			if (run.strikethrough && run.text.width > 0) {
				sheet.rect(cursor, baseline - run.size * 0.3, run.text.width, ruleThickness);
				sheet.op('f');
			}
			cursor += run.text.width;
			if (run.text.missingGlyphs) onMissingGlyphs();
		}
		if (section) sheet.endMarked();
		y += pitch;
	}
	return continuations;
}
