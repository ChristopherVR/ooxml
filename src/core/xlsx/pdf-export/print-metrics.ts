import { staticPdfText, type PdfFontSet } from '../../pdf/write';
import { createPrintGridMetrics } from '../layout/metrics';
import { fitRowHeights } from '../layout/row-autofit';
import { fontFamilyName } from '../layout/style-view';
import { DEFAULT_MAX_DIGIT_WIDTH } from '../layout/units';
import type { Font, Workbook, Worksheet } from '../model';

const DIGITS = '0123456789';
const SCREEN_DPI = 96;
const PRINT_DPI = 600;

// Regular-face digit advances observed in the fonts embedded by Excel's native PDF export.
const STANDARD_DIGIT_ADVANCE = new Map([
	['calibri', 1038 / 2048],
	['aptos narrow', 1038 / 2048],
	['arial', 1139 / 2048],
]);

function digitWidths(font: Font, family: string, fonts: PdfFontSet) {
	const size = font.size ?? 11;
	const supplied = fonts.fonts.find(
		(face) =>
			face.family.trim().toLowerCase() === family &&
			face.bold === !!font.bold &&
			face.italic === !!font.italic &&
			face.covers(DIGITS),
	);
	const advance = supplied
		? Math.max(...Array.from(DIGITS, (digit) => supplied.width(digit)))
		: font.bold || font.italic
			? undefined
			: STANDARD_DIGIT_ADVANCE.get(family);
	const points = (advance ?? 0) * size;
	if (!Number.isFinite(points) || points <= 0)
		return { screen: DEFAULT_MAX_DIGIT_WIDTH, print: DEFAULT_MAX_DIGIT_WIDTH };
	return {
		screen: Math.max(1, Math.round((points * SCREEN_DPI) / 72)),
		print: Math.ceil((points * PRINT_DPI) / 72) * (SCREEN_DPI / PRINT_DPI),
	};
}

export function pdfGridMetrics(
	workbook: Workbook,
	sheetIndex: number,
	sheet: Worksheet,
	fonts: PdfFontSet,
) {
	const font = workbook.styles[0]?.font ?? {};
	const family = fontFamilyName(font, workbook.theme).trim().toLowerCase();
	let points = sheet.defaultRowHeight;
	if (
		!sheet.format?.customHeight &&
		(font.size ?? 11) === 11 &&
		!font.bold &&
		!font.italic &&
		points >= 14.5 &&
		points <= 15
	) {
		// Excel recomputes these automatic row heights for its print device. An authored
		// sheet or row height remains in points.
		if (family === 'calibri') points = 14.52;
		else if (family === 'aptos narrow') points = 15.24;
	}
	const digits = digitWidths(font, family, fonts);
	const metrics = createPrintGridMetrics(sheet, digits, points);
	const wrappingStyles = new Set<number>();
	for (const [i, style] of workbook.styles.entries()) {
		const a = style.alignment;
		if (a?.wrapText || a?.horizontal === 'justify' || a?.horizontal === 'distributed')
			wrappingStyles.add(i);
	}
	if (!wrappingStyles.size || sheet.format?.customHeight) return metrics;
	const automaticRows: number[] = [];
	for (const [row, cells] of sheet.rows) {
		const info = sheet.rowInfo.get(row);
		if (info?.height !== undefined || info?.hidden || info?.customHeight) continue;
		for (const cell of cells.values()) {
			if (cell.value !== null && wrappingStyles.has(cell.styleId ?? 0)) {
				automaticRows.push(row);
				break;
			}
		}
	}
	if (!automaticRows.length) return metrics;
	const fitted = fitRowHeights(
		workbook,
		sheetIndex,
		automaticRows,
		(text, { family, sizePx: size, bold, italic }) =>
			staticPdfText(text, { family, size, bold, italic }, fonts).width,
		metrics.colWidth,
	);
	const rowInfo = new Map(sheet.rowInfo);
	for (const [row, height] of fitted) {
		if (height > sheet.defaultRowHeight && height > points)
			rowInfo.set(row, { ...rowInfo.get(row), height });
	}
	return createPrintGridMetrics({ ...sheet, rowInfo }, digits, points);
}
