/**
 * Page borders and line numbers for the Word PDF export, in the places Print Layout draws them
 * (`print-page-borders.ts`, `print-line-numbers.ts`): the borders as vector lines around the
 * section's border box, the numbers as real text right-aligned at the numbering distance left of
 * each counted line, on its baseline, in the Line Number style's font. DOM-free.
 */
import {
	resolveRunFormatting,
	themeRunFont,
	type DocumentModel,
	type PageBorders,
	type TextRun,
} from '../index';
import {
	DEFAULT_FONT_SIZE_PT,
	borderShadowRects,
	inFlow,
	layoutBorder,
	type LayoutFragment,
	type LayoutLine,
	type LayoutPageBox,
	type TextMeasurer,
} from '../layout/index';
import {
	pageBorderRect,
	pageLineNumberMarks,
	suppressedLineNumberParagraphs,
	type LineNumberMark,
} from './page-marks';
import { paintBorderShadows, paragraphFrame, type DocxPdfPainter } from './pdf-blocks';
import type { DocxPdfReportBuilder } from './pdf-report';
import { inWordPdfPagePoints, wordPdfPx } from './pdf-units';
import {
	wordPdfBoxOriginPx,
	wordPdfFontSizePx,
	wordPdfPageColumnPx,
	wordPdfPageRowPt,
} from './pdf-word-baseline';

/** The marks of one page. */
export interface DocxPdfPageMarks {
	borders?: PageBorders;
	lineNumbers: ReadonlyMap<LayoutLine, LineNumberMark>;
}

/** Word draws a separator between used columns down to the section's last line on that page. */
export function paintColumnSeparators(painter: DocxPdfPainter, page: LayoutPageBox): void {
	const { columns } = page;
	if (columns.length < 2 || !columns.some((column) => column.separator ?? page.columnSeparator))
		return;
	const sectionBottoms = new Map<number, number>();
	const ends = columns.map((column) => {
		const start = column.startYPx ?? 0;
		const end = column.blocks.reduce(
			(bottom, block) => (inFlow(block) ? Math.max(bottom, block.yPx + block.heightPx) : bottom),
			start,
		);
		const section = column.sectionIndex ?? page.sectionIndex;
		sectionBottoms.set(section, Math.max(sectionBottoms.get(section) ?? 0, end));
		return end;
	});
	const width = page.widthPx;
	const height = page.heightPx;
	const rules = columns.flatMap((column, index) => {
		const left = columns[index - 1];
		const section = column.sectionIndex ?? page.sectionIndex;
		const start = column.startYPx ?? 0;
		if (
			!left ||
			!(column.separator ?? page.columnSeparator) ||
			(left.sectionIndex ?? page.sectionIndex) !== section ||
			(ends[index - 1] ?? 0) <= (left.startYPx ?? 0) ||
			(ends[index] ?? 0) <= start
		)
			return [];
		// Word lays out the left column in whole twips before it centers the rule in the gap.
		const leftWidth = Math.floor(left.widthPx * 15 + 1e-9) / 15;
		const gap = column.xPx - left.xPx - left.widthPx;
		const center = page.marginLeftPx + left.xPx + leftWidth + gap / 2;
		const bottom = Math.min(
			sectionBottoms.get(section) ?? 0,
			column.endYPx ?? height - page.marginTopPx - page.marginBottomPx,
		);
		if (bottom <= start) return [];
		const edge = (x: number) => Math.fround(wordPdfPageColumnPx(x, width) * 0.75);
		return [
			{
				left: edge(center - 0.5),
				right: edge(center + 0.5),
				top: Math.fround(wordPdfPageRowPt(wordPdfBoxOriginPx(page.marginTopPx + start), height)),
				bottom: Math.fround(
					wordPdfPageRowPt(wordPdfBoxOriginPx(page.marginTopPx + bottom), height),
				),
			},
		];
	});
	if (!rules.length) return;
	const point = (value: number) => Number(value.toPrecision(5));
	const paint = () =>
		inWordPdfPagePoints(painter.page, height, () => {
			painter.page.op('0 g');
			for (const rule of rules) {
				painter.page.rect(
					point(rule.left),
					point(rule.bottom),
					point(rule.right - rule.left),
					point(rule.top - rule.bottom),
				);
				painter.page.op('f*');
			}
		});
	const tagger = painter.hooks?.tagger;
	if (tagger) tagger.asArtifact(paint);
	else paint();
}

/** Every page's marks; line numbers count through all pages, written or not. */
export function pageMarks(
	model: DocumentModel,
	pages: readonly LayoutPageBox[],
): DocxPdfPageMarks[] {
	const numbering = (model.sections ?? []).map((section) =>
		section.lineNumberSettings && section.rightToLeft
			? { ...section.lineNumberSettings, rightToLeft: true }
			: section.lineNumberSettings,
	);
	const numbered = numbering.some(Boolean);
	const suppressed = numbered ? suppressedLineNumberParagraphs(model) : undefined;
	const counter = { next: 1, section: -1 };
	return pages.map((page) => {
		const borders = model.sections?.[page.sectionIndex]?.pageBorders;
		const lineNumbers = new Map<LayoutLine, LineNumberMark>();
		if (numbered)
			pageLineNumberMarks(
				page,
				numbering,
				counter,
				suppressed,
				(line, mark, columnLeftPx, columnRightPx) => {
					// Word snaps the column and the numbering distance separately to the printer grid.
					const rightPx = wordPdfBoxOriginPx(columnLeftPx) - wordPdfPx(columnLeftPx - mark.rightPx);
					const leftPx =
						mark.leftPx === undefined
							? undefined
							: wordPdfBoxOriginPx(columnRightPx) + wordPdfPx(mark.leftPx - columnRightPx);
					lineNumbers.set(line, { ...mark, rightPx, ...(leftPx === undefined ? {} : { leftPx }) });
				},
			);
		return {
			...(borders ? { borders } : {}),
			lineNumbers,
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
	const { bands } = rect;
	if (bands) {
		const pdf = painter.page;
		paintBorderShadows(
			pdf,
			rect.leftPx,
			rect.topPx,
			borderShadowRects(present, rect.widthPx, rect.heightPx),
		);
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
	if (!Object.keys(present).length) return;
	paragraphFrame(
		painter.page,
		{
			leftPx: rect.leftPx,
			widthPx: rect.widthPx,
			borders: present,
			...(sides.top?.shadow ? { shadowTopPx: sides.top.widthPx } : {}),
		},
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
		(model.theme ? themeRunFont(model.theme, formatting.fontTheme?.ascii, 'ascii') : undefined) ??
		'Calibri';
	return {
		fontFamily: family,
		fontSizePt: formatting.fontSize ?? DEFAULT_FONT_SIZE_PT,
		...(formatting.color ? { color: formatting.color } : {}),
		...(formatting.bold ? { bold: true } : {}),
		...(formatting.italic ? { italic: true } : {}),
	};
}

export function lineNumberPainter(
	painter: DocxPdfPainter,
	marks: ReadonlyMap<LayoutLine, LineNumberMark> | undefined,
	model: DocumentModel,
	measurer: TextMeasurer,
): ((line: LayoutLine) => void) | undefined {
	if (!marks?.size) return undefined;
	const font = lineNumberFont(model);
	const spec = {
		family: font.fontFamily,
		sizePx: (font.fontSizePt * 96) / 72,
		...(font.bold ? { bold: true } : {}),
		...(font.italic ? { italic: true } : {}),
	};
	const deviceSpec = { ...spec, sizePx: wordPdfPx(spec.sizePx) };
	return (bodyLine) => {
		const mark = marks.get(bodyLine);
		if (!mark) return;
		painter.hooks?.decoration();
		const text = String(mark.number);
		const digits = [...text];
		const advancesPx = digits.map((digit) => wordPdfPx(measurer.widthOf(digit, deviceSpec)));
		const deviceWidthPx = advancesPx.reduce((width, advance) => width + advance, 0);
		const face = painter.text.fonts.prefers(spec.family)
			? painter.text.fonts.pick(spec.family, !!font.bold, !!font.italic, text)
			: undefined;
		// The margin label keeps each digit's rounded advance, even when body text would adjust it.
		const drawSizePx = wordPdfFontSizePx(spec.sizePx, painter.text.pageHeightPx);
		const spacing = face
			? painter.text.leaders?.wordPdfCharacterSpacing(
					advancesPx.map((advance) => (advance * 600) / 96),
					digits.map((digit) => face.pdfWidth?.(digit) ?? Math.round(face.width(digit) * 1000)),
					drawSizePx,
					0,
					digits.length,
				)
			: undefined;
		const sizePx = spacing === undefined ? spec.sizePx : drawSizePx;
		const fragment: LayoutFragment = {
			...font,
			text,
			xPx: 0,
			fontSizePt: (sizePx * 72) / 96,
			widthPx: measurer.widthOf(text, { ...spec, sizePx }) + (spacing ?? 0) * digits.length,
			runIndex: 0,
			...(spacing !== undefined ? { characterSpacingPx: spacing } : {}),
		};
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
		painter.text.draw(
			painter.page,
			fragment,
			mark.leftPx ?? mark.rightPx - deviceWidthPx,
			line,
			mark.topPx,
		);
	};
}

/**
 * Draws a page's marks: `back` the borders set behind the text (`w:zOrder="back"`), `front` the
 * the remaining borders.
 */
export function paintPageMarks(
	painter: DocxPdfPainter,
	page: LayoutPageBox,
	marks: DocxPdfPageMarks | undefined,
	layer: 'back' | 'front',
	model: DocumentModel,
	report: DocxPdfReportBuilder,
): void {
	if (!marks) return;
	const back = marks.borders?.zOrder === 'back';
	if (marks.borders && back === (layer === 'back'))
		paintBorders(painter, page, marks.borders, model, report);
}
