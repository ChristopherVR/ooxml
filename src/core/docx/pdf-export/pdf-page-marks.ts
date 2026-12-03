/**
 * Page borders and line numbers for the Word PDF export, in the places Print Layout draws them
 * (`print-page-borders.ts`, `print-line-numbers.ts`): the borders as vector lines around the
 * section's border box, the numbers as real text right-aligned at the numbering distance left of
 * each counted line, on its baseline, in the Line Number style's font. DOM-free.
 */
import { resolveRunFormatting, type DocumentModel, type PageBorders, type TextRun } from '../index';
import { resolveThemeFontReference } from '../default-theme';
import {
	DEFAULT_FONT_SIZE_PT,
	layoutBorder,
	type LayoutFragment,
	type LayoutPageBox,
	type TextMeasurer,
} from '../layout/index';
import {
	pageBorderRect,
	pageLineNumberMarks,
	suppressedLineNumberParagraphs,
	type LineNumberMark,
} from './page-marks';
import { paragraphFrame, type DocxPdfPainter } from './pdf-blocks';
import type { DocxPdfReportBuilder } from './pdf-report';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';

/** The marks of one page. */
export interface DocxPdfPageMarks {
	borders?: PageBorders;
	lineNumbers: LineNumberMark[];
}

/** Every page's marks; line numbers count through all pages, written or not. */
export function pageMarks(
	model: DocumentModel,
	pages: readonly LayoutPageBox[],
): DocxPdfPageMarks[] {
	const numbering = (model.sections ?? []).map((section) => section.lineNumberSettings);
	const numbered = numbering.some(Boolean);
	const suppressed = numbered ? suppressedLineNumberParagraphs(model) : undefined;
	const counter = { next: 1, section: -1 };
	return pages.map((page) => {
		const borders = model.sections?.[page.sectionIndex]?.pageBorders;
		return {
			...(borders ? { borders } : {}),
			lineNumbers: numbered ? pageLineNumberMarks(page, numbering, counter, suppressed) : [],
		};
	});
}

function paintBorders(
	painter: DocxPdfPainter,
	page: LayoutPageBox,
	borders: PageBorders,
	model: DocumentModel,
	report: DocxPdfReportBuilder,
): void {
	const rect = pageBorderRect(page, borders);
	if (!rect) return;
	const { bands } = rect;
	if (bands) {
		const pdf = painter.page;
		const pt = 72 / 96;
		inWordPdfPagePoints(pdf, page.heightPx, () => {
			for (const band of bands) {
				pdf.op(`${band.grey} g`);
				pdf.rect(
					band.leftPx * pt,
					pdf.height - (band.topPx + band.heightPx) * pt,
					band.widthPx * pt,
					band.heightPx * pt,
				);
				pdf.op('f*');
			}
		});
		return;
	}
	const side = (name: 'top' | 'left' | 'bottom' | 'right') => {
		const resolved = layoutBorder(borders[name], model.theme);
		if (borders[name]?.art && resolved)
			report.note('Page art borders are written to PDF as plain lines.');
		return resolved && { ...resolved, spacePx: 0 };
	};
	const sides = {
		top: side('top'),
		left: side('left'),
		bottom: side('bottom'),
		right: side('right'),
	};
	const present = Object.fromEntries(Object.entries(sides).filter(([, value]) => value));
	if (!Object.keys(present).length) return;
	paragraphFrame(
		painter.page,
		{ leftPx: rect.leftPx, widthPx: rect.widthPx, borders: present },
		0,
		rect.topPx,
		rect.heightPx,
		false,
	);
}

/** The Line Number character style over the document defaults, with theme fonts resolved. */
function lineNumberFont(model: DocumentModel) {
	const formatting = resolveRunFormatting({ text: '', style: 'LineNumber' } as TextRun, {
		runCatalog: model.characterStyles,
	});
	const family =
		formatting.fontFamily ??
		(model.theme
			? resolveThemeFontReference(model.theme, formatting.fontTheme?.ascii, 'ascii')
			: undefined) ??
		'Calibri';
	return {
		fontFamily: family,
		fontSizePt: formatting.fontSize ?? DEFAULT_FONT_SIZE_PT,
		...(formatting.color ? { color: formatting.color } : {}),
		...(formatting.bold ? { bold: true } : {}),
		...(formatting.italic ? { italic: true } : {}),
	};
}

function paintLineNumbers(
	painter: DocxPdfPainter,
	marks: readonly LineNumberMark[],
	model: DocumentModel,
	measurer: TextMeasurer,
): void {
	if (!marks.length) return;
	const font = lineNumberFont(model);
	const spec = {
		family: font.fontFamily,
		sizePx: (font.fontSizePt * 96) / 72,
		...(font.bold ? { bold: true } : {}),
		...(font.italic ? { italic: true } : {}),
	};
	for (const mark of marks) {
		const text = String(mark.number);
		const widthPx = measurer.widthOf(text, spec);
		const fragment: LayoutFragment = { ...font, text, xPx: 0, widthPx, runIndex: 0 };
		const line = {
			yPx: 0,
			heightPx: mark.heightPx,
			baselinePx: mark.baselinePx - mark.topPx,
			...(mark.extraBelowPx !== undefined ? { extraBelowPx: mark.extraBelowPx } : {}),
			...(mark.spaceAfterPx !== undefined ? { spaceAfterPx: mark.spaceAfterPx } : {}),
			fragments: [fragment],
			sourceStart: 0,
			sourceEnd: 0,
		};
		const drawnWidth = (widthPx * wordPdfPx(spec.sizePx)) / spec.sizePx;
		const left = wordPdfBorderPx(mark.rightPx) - wordPdfPx(drawnWidth);
		painter.text.draw(painter.page, fragment, left, line, mark.topPx);
	}
}

/**
 * Draws a page's marks: `back` the borders set behind the text (`w:zOrder="back"`), `front` the
 * line numbers and the other borders.
 */
export function paintPageMarks(
	painter: DocxPdfPainter,
	page: LayoutPageBox,
	marks: DocxPdfPageMarks | undefined,
	layer: 'back' | 'front',
	model: DocumentModel,
	measurer: TextMeasurer,
	report: DocxPdfReportBuilder,
): void {
	if (!marks) return;
	const back = marks.borders?.zOrder === 'back';
	if (marks.borders && back === (layer === 'back'))
		paintBorders(painter, page, marks.borders, model, report);
	if (layer === 'front') paintLineNumbers(painter, marks.lineNumbers, model, measurer);
}
