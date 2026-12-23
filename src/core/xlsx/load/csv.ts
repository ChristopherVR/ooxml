// CSV (RFC 4180) reading and writing for the workbook model: quoted fields with doubled quotes,
// embedded line breaks, CRLF/LF/CR line endings, a leading byte-order mark and delimiter
// detection between comma, semicolon and tab.
import { finishCalculation } from '../pending-calculation';
import { usedRange } from '../cells';
import type { Cell, Workbook } from '../model';
import { formatValue } from '../numfmt/index';
import { styleAt, internStyle } from '../styles';
import { createWorkbook } from '../workbook';
import { createFieldReader, type CsvImportOptions } from './csv-import';
import { parseCsv, type CsvOptions } from './csv-parse';

export { detectDelimiter, parseCsv, type CsvOptions } from './csv-parse';

/** Characters Excel does not allow in a sheet name, replaced when a file name becomes one. */
const INVALID_SHEET_CHARS = /[\\/?*[\]:]/g;

/** A valid sheet name derived from a file name (`report.csv` -> `report`). */
export function sheetNameFromFileName(fileName: string | undefined): string {
	const base = (fileName ?? '').split(/[\\/]/).pop() ?? '';
	const dot = base.lastIndexOf('.');
	const stem = (dot < 0 ? base : base.slice(0, dot)).replace(INVALID_SHEET_CHARS, '_');
	let start = 0;
	let end = stem.length;
	while (start < end && stem[start] === "'") start++;
	while (end > start && stem[end - 1] === "'") end--;
	const trimmed = stem.slice(start, end).slice(0, 31).trim();
	return trimmed && trimmed.toLowerCase() !== 'history' ? trimmed : 'Sheet1';
}

export interface CsvWorkbookOptions extends CsvOptions, CsvImportOptions {
	sheetName?: string;
	/**
	 * Treat fields starting with `=` as formulas, as Excel does when it opens a CSV. Off by
	 * default: a CSV from an untrusted source must not inject formulas (`=HYPERLINK(...)`,
	 * `=WEBSERVICE(...)`) into the workbook, so such fields are imported as text.
	 */
	formulas?: boolean;
}

/**
 * A one-sheet workbook from CSV text. Each field of a General column goes through
 * `parseCellInput`, so numbers, dates, percentages, booleans and errors become typed cells as
 * Excel opens them; `=` fields become formulas only with `formulas: true` and are text otherwise.
 * The {@link CsvImportOptions} turn single conversions off, set column formats (text, a date
 * order, skip) and the number separators; conversions that change data are reported in
 * `workbook.warnings`. Throws `RangeError` for invalid options.
 */
export function csvToWorkbook(text: string, options: CsvWorkbookOptions = {}): Workbook {
	const workbook = createWorkbook({ sheets: [options.sheetName ?? 'Sheet1'] });
	workbook.format = 'csv';
	const sheet = workbook.sheets[0];
	if (!sheet) return workbook;
	const reader = createFieldReader(options, workbook.date1904);
	const base = styleAt(workbook, 0);
	const formats = new Map<string, number>();
	const rows = parseCsv(
		text,
		options.delimiter === undefined ? {} : { delimiter: options.delimiter },
	);
	rows.forEach((fields, row) => {
		fields.forEach((field, source) => {
			if (field === '') return;
			const col = reader.target(source);
			if (col < 0) return;
			const parsed = reader.read(field, row, source);
			const cell: Cell = { value: parsed.value };
			if (parsed.formula !== undefined) cell.formula = parsed.formula;
			if (parsed.numFmt && parsed.numFmt !== 'General') {
				let styleId = formats.get(parsed.numFmt);
				if (styleId === undefined) {
					styleId = internStyle(workbook, { ...base, numFmt: parsed.numFmt });
					formats.set(parsed.numFmt, styleId);
				}
				if (styleId) cell.styleId = styleId;
			}
			let cells = sheet.rows.get(row);
			if (!cells) {
				cells = new Map();
				sheet.rows.set(row, cells);
			}
			cells.set(col, cell);
		});
	});
	workbook.warnings.push(...reader.warnings());
	return workbook;
}

/** Leading characters a spreadsheet may read as the start of a formula (OWASP CSV injection). */
const FORMULA_TRIGGER = /^[=+\-@\t\r]/;

/**
 * A text value that would run as a formula when the CSV is opened in a spreadsheet, prefixed
 * with a single quote so it stays text (OWASP CSV injection guidance). Numbers such as `-5` are
 * not text cells and are never prefixed.
 */
export function neutraliseCsvFormula(text: string): string {
	return FORMULA_TRIGGER.test(text) ? `'${text}` : text;
}

export interface CsvWriteOptions extends CsvOptions {
	/**
	 * Prefix text that starts with `=`, `+`, `-`, `@`, tab or carriage return with `'` so a
	 * spreadsheet opening the file does not evaluate it. On by default.
	 */
	escapeFormulas?: boolean;
}

function quoteField(text: string, delimiter: string): string {
	return text.includes(delimiter) || /["\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

/**
 * One sheet as CSV: each cell's formatted display text (as Excel's CSV export writes it), rows
 * from A1 to the end of the used range padded to the same width, CRLF line endings. Text that a
 * spreadsheet would evaluate as a formula is neutralised (see {@link neutraliseCsvFormula}).
 */
export function sheetToCsv(
	workbook: Workbook,
	sheetIndex: number,
	options: CsvWriteOptions = {},
): string {
	finishCalculation(workbook);
	const escape = options.escapeFormulas ?? true;
	const sheet = workbook.sheets[sheetIndex];
	if (!sheet) throw new RangeError(`No sheet at index ${sheetIndex}`);
	const delimiter = options.delimiter ?? ',';
	const range = usedRange(sheet);
	if (!range) return '';
	const lines: string[] = [];
	let blankLine: string | undefined;
	for (let row = 0; row <= range.end.row; row++) {
		const cells = sheet.rows.get(row);
		if (!cells?.size) {
			if (blankLine === undefined) {
				const empty = quoteField('', delimiter);
				blankLine = range.end.col >= 0 ? empty + (delimiter + empty).repeat(range.end.col) : '';
			}
			lines.push(blankLine);
			continue;
		}
		const fields: string[] = [];
		for (let col = 0; col <= range.end.col; col++) {
			const cell = cells.get(col);
			let text = cell
				? formatValue(cell.value, styleAt(workbook, cell.styleId).numFmt, {
						date1904: workbook.date1904,
					}).text
				: '';
			if (escape && typeof cell?.value === 'string') text = neutraliseCsvFormula(text);
			fields.push(quoteField(text, delimiter));
		}
		lines.push(fields.join(delimiter));
	}
	return `${lines.join('\r\n')}\r\n`;
}
