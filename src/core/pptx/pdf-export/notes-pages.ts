import { PdfVectorPage as NotesPage, parseColor, staticPdfText } from '../../pdf/write';
// Public types from the entry, as in write-pages.ts: the declaration bundle keeps them as imports, so
// the pages and fonts a host passes in are the same types as its own.
import type { PdfFontSet, PdfStructElement, PdfVectorPage } from 'ooxml-core/pdf/write';
import type { PptxNotesMaster, PptxSlide } from '../core/types';
import { svgTextLines } from '../converter/svg-text-lines';
import { svgBulletSegments } from '../converter/svg-bullet-markers';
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
	slide: Pick<PptxSlide, 'notes' | 'notesSegments' | 'notesShapes'>;
	master: PptxNotesMaster | undefined;
	fonts: PdfFontSet;
	onMissingGlyphs: () => void;
	section?: PdfStructElement | undefined;
}

/** Place selectable speaker notes in the authored master body, preserving overflow pages. */
export function paintPptxPdfNotes({
	page,
	slideBox,
	slide,
	master,
	fonts,
	onMissingGlyphs,
	section,
}: PaintNotesOptions): PdfVectorPage[] {
	const richNotes = slide.notesSegments
		?.map((segment) => segment.text)
		.join('')
		.trim();
	const notes = slide.notes ?? richNotes;
	if (!notes) return [];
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
	const lines = svgTextLines(
		svgBulletSegments(segments),
		width,
		size,
		style.family,
		(text, font) => staticPdfText(text, font, fonts).width,
	);
	const layout = lines.map((line) => {
		const paragraph = line[0]?.style;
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
		return { line, lineSize, pitch };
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
	for (const { line, lineSize, pitch } of layout) {
		if (y + lineSize > lastBaseline) {
			sheet = new NotesPage(page.width, page.height);
			sheet.concat([1, 0, 0, -1, 0, sheet.height]);
			continuations.push(sheet);
			y = PDF_SLIDE_MARGIN;
			lastBaseline = sheet.height - PDF_SLIDE_MARGIN;
		}
		const runs = line.map((run) => ({
			text: staticPdfText(
				run.text,
				{
					family: run.style.fontFamily ?? style.family,
					size: run.style.fontSize ?? size,
					...(run.style.bold && { bold: true }),
					...(run.style.italic && { italic: true }),
				},
				fonts,
			),
			size: run.style.fontSize ?? size,
			underline: Boolean(run.style.underline),
			strikethrough: Boolean(run.style.strikethrough),
			color: parseColor(run.style.color) ?? color,
		}));
		const textWidth = runs.reduce((total, run) => total + run.text.width, 0);
		const paraStyle = line[0]?.style;
		const align = paraStyle?.align ?? level?.alignment;
		const marginLeft =
			paraStyle?.paragraphMarginLeft !== undefined && Number.isFinite(paraStyle.paragraphMarginLeft)
				? Math.max(0, paraStyle.paragraphMarginLeft * POINTS_PER_PIXEL)
				: 0;
		const availWidth = Math.max(1, width - marginLeft);
		let cursor =
			x +
			marginLeft +
			(align === 'right'
				? availWidth - textWidth
				: align === 'center'
					? (availWidth - textWidth) / 2
					: 0);
		const baseline = y + lineSize;
		section?.kids.push({ type: 'P', kids: [{ page: sheet, mcid: sheet.beginMarked('P') }] });
		for (const run of runs) {
			const r = run.color?.r ?? 0;
			const g = run.color?.g ?? 0;
			const b = run.color?.b ?? 0;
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
