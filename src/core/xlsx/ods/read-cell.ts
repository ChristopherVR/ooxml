// One OpenDocument table cell to a workbook cell: typed value, text paragraphs, formula and note.
import { isStorableHyperlinkHref } from '../../opc/safe-href';
import { MAX_COL, MAX_ROW } from '../address';
import { dateToSerial } from '../numfmt/date';
import { cellError, isErrorCode, type Cell, type CellValue, type Comment } from '../model';
import { openFormulaToExcel } from './formula-read';
import { NS, attr, childNodes, intAttr, is, kids } from './odf';

/** Longest text a cell holds in Excel. */
export const MAX_CELL_TEXT = 32_767;

export interface CellText {
	text: string;
	/** The text was cut at {@link MAX_CELL_TEXT}. */
	truncated?: boolean;
	href?: string;
}

/** The text of a cell's paragraphs, with spaces, tabs and line breaks restored. */
export function cellText(cell: Element): CellText {
	let href: string | undefined;
	let length = 0;
	let truncated = false;
	// Everything appended passes here, so no cell holds more than Excel allows.
	const take = (text: string): string => {
		const room = MAX_CELL_TEXT - length;
		if (text.length <= room) {
			length += text.length;
			return text;
		}
		truncated = true;
		length = MAX_CELL_TEXT;
		return room > 0 ? text.slice(0, room) : '';
	};
	const inline = (node: Element): string => {
		let out = '';
		for (const n of childNodes(node)) out += typeof n === 'string' ? take(n) : element(n);
		return out;
	};
	const element = (el: Element): string => {
		if (el.namespaceURI !== NS.text) return '';
		switch (el.localName) {
			case 's':
				return take(' '.repeat(Math.min(intAttr(el, NS.text, 'c', 1), 4096)));
			case 'tab':
				return take('\t');
			case 'line-break':
				return take('\n');
			case 'a':
				href ??= attr(el, NS.xlink, 'href');
				return inline(el);
			case 'span':
				return inline(el);
			default:
				return '';
		}
	};
	const paragraphs: string[] = [];
	for (const p of kids(cell))
		if (p.namespaceURI === NS.text && (p.localName === 'p' || p.localName === 'h'))
			paragraphs.push(inline(p));
	const text = paragraphs.join('\n').slice(0, MAX_CELL_TEXT);
	const out: CellText = { text };
	if (href !== undefined) out.href = href;
	if (truncated || text.length < paragraphs.join('\n').length) out.truncated = true;
	return out;
}

/** An ODF date or date-time; a zone suffix (`Z`, `+02:00`) is ignored, the wall time is kept. */
function parseDate(raw: string, date1904: boolean): number | undefined {
	const m =
		/^(-?\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d)(?:\.(\d+))?)?(?:Z|[+-]\d\d:\d\d)?$/.exec(
			raw,
		);
	if (!m) return undefined;
	const [, y, mo, d, h = '0', mi = '0', s = '0', frac = '0'] = m;
	const date = new Date(0);
	date.setUTCFullYear(Number(y), Number(mo) - 1, Number(d));
	date.setUTCHours(Number(h), Number(mi), Number(s), Math.round(Number(`0.${frac}`) * 1000));
	const serial = dateToSerial(date, date1904);
	return Number.isFinite(serial) ? serial : undefined;
}

function parseTime(raw: string): number | undefined {
	const m = /^(-)?P(?:(\d+)D)?T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?$/.exec(raw);
	if (!m) return undefined;
	const [, sign, d = '0', h = '0', mi = '0', s = '0'] = m;
	const value = Number(d) + (Number(h) * 3600 + Number(mi) * 60 + Number(s)) / 86400;
	return sign ? -value : value;
}

export type ValueKind =
	| 'float'
	| 'percentage'
	| 'currency'
	| 'date'
	| 'time'
	| 'boolean'
	| 'string'
	| 'error'
	| undefined;

export interface ReadCell {
	cell: Cell;
	kind: ValueKind;
	href?: string;
	/** The cell text was cut at Excel's limit. */
	truncated?: boolean;
	/** True when the formula could not be converted and only its value is kept. */
	formulaDropped?: boolean;
}

function typedValue(el: Element, kind: ValueKind, text: string, date1904: boolean): CellValue {
	const number = (raw: string | undefined): CellValue => {
		const n = raw === undefined || raw.trim() === '' ? Number.NaN : Number(raw);
		return Number.isFinite(n) ? n : null;
	};
	switch (kind) {
		case 'float':
		case 'percentage':
		case 'currency':
			return number(attr(el, NS.office, 'value'));
		case 'date':
			return parseDate(attr(el, NS.office, 'date-value') ?? '', date1904) ?? null;
		case 'time':
			return parseTime(attr(el, NS.office, 'time-value') ?? '') ?? null;
		case 'boolean':
			return attr(el, NS.office, 'boolean-value') === 'true';
		case 'error': {
			const code = (attr(el, NS.office, 'string-value') || text).trim();
			return cellError(isErrorCode(code) ? code : '#VALUE!');
		}
		case 'string':
			return (attr(el, NS.office, 'string-value') ?? text).slice(0, MAX_CELL_TEXT);
		default:
			return null;
	}
}

/** The cell of a `table:table-cell` element (without its style). */
export function readCell(el: Element, row: number, col: number, date1904 = false): ReadCell {
	const { text, href, truncated } = cellText(el);
	let kind = attr(el, NS.office, 'value-type') as ValueKind;
	if (attr(el, NS.calcext, 'value-type') === 'error') kind = 'error';
	const cell: Cell = { value: typedValue(el, kind, text, date1904) };
	const out: ReadCell = { cell, kind };
	if (truncated) out.truncated = true;
	if (href !== undefined) out.href = href;
	const raw = attr(el, NS.table, 'formula');
	if (raw) {
		const m = /^(?:([A-Za-z][\w.-]*):)?=?(.*)$/s.exec(raw);
		const formula =
			m && (m[1] === undefined || m[1].toLowerCase() === 'of')
				? openFormulaToExcel(m[2] ?? '')
				: undefined;
		if (formula) {
			cell.formula = formula;
			const cols = intAttr(el, NS.table, 'number-matrix-columns-spanned', 0);
			const rows = intAttr(el, NS.table, 'number-matrix-rows-spanned', 0);
			if (cols > 1 || rows > 1)
				cell.arrayRange = {
					start: { row, col },
					end: {
						row: Math.min(row + Math.max(rows, 1) - 1, MAX_ROW),
						col: Math.min(col + Math.max(cols, 1) - 1, MAX_COL),
					},
				};
		} else out.formulaDropped = true;
	}
	return out;
}

/** The note of a cell, if it has one. */
export function readNote(el: Element, row: number, col: number): Comment | undefined {
	const note = kids(el).find((e) => is(e, NS.office, 'annotation'));
	if (!note) return undefined;
	const lines = kids(note)
		.filter((e) => is(e, NS.text, 'p'))
		.map((p) => p.textContent ?? '');
	const creator = kids(note).find((e) => is(e, NS.dc, 'creator'))?.textContent ?? '';
	const date = kids(note).find((e) => is(e, NS.dc, 'date'))?.textContent;
	return {
		address: { row, col },
		author: creator,
		text: lines.join('\n'),
		...(date ? { date } : {}),
	};
}

export const storableHref = (href: string | undefined): string | undefined =>
	href !== undefined && isStorableHyperlinkHref(href) ? href : undefined;
