// One OpenDocument table cell to a workbook cell: typed value, text paragraphs, formula and note.
import { isStorableHyperlinkHref } from '../../opc/safe-href';
import { dateToSerial } from '../numfmt/date';
import { cellError, isErrorCode, type Cell, type CellValue, type Comment } from '../model';
import { openFormulaToExcel } from './formula-read';
import { NS, attr, childNodes, intAttr, is, kids } from './odf';

export interface CellText {
	text: string;
	href?: string;
}

/** The text of a cell's paragraphs, with spaces, tabs and line breaks restored. */
export function cellText(cell: Element): CellText {
	let href: string | undefined;
	const inline = (node: Element): string => {
		let out = '';
		for (const n of childNodes(node)) out += typeof n === 'string' ? n : element(n);
		return out;
	};
	const element = (el: Element): string => {
		if (el.namespaceURI !== NS.text) return '';
		switch (el.localName) {
			case 's':
				return ' '.repeat(Math.min(intAttr(el, NS.text, 'c', 1), 4096));
			case 'tab':
				return '\t';
			case 'line-break':
				return '\n';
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
	const text = paragraphs.join('\n');
	return href === undefined ? { text } : { text, href };
}

function parseDate(raw: string): number | undefined {
	const m = /^(-?\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d)(?:\.(\d+))?)?Z?$/.exec(raw);
	if (!m) return undefined;
	const [, y, mo, d, h = '0', mi = '0', s = '0', frac = '0'] = m;
	const date = new Date(0);
	date.setUTCFullYear(Number(y), Number(mo) - 1, Number(d));
	date.setUTCHours(Number(h), Number(mi), Number(s), Math.round(Number(`0.${frac}`) * 1000));
	const serial = dateToSerial(date);
	return Number.isFinite(serial) ? serial : undefined;
}

function parseTime(raw: string): number | undefined {
	const m = /^P(?:(\d+)D)?T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?$/.exec(raw);
	if (!m) return undefined;
	const [, d = '0', h = '0', mi = '0', s = '0'] = m;
	return Number(d) + (Number(h) * 3600 + Number(mi) * 60 + Number(s)) / 86400;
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
	/** True when the formula could not be converted and only its value is kept. */
	formulaDropped?: boolean;
}

function typedValue(el: Element, kind: ValueKind, text: string): CellValue {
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
			return parseDate(attr(el, NS.office, 'date-value') ?? '') ?? null;
		case 'time':
			return parseTime(attr(el, NS.office, 'time-value') ?? '') ?? null;
		case 'boolean':
			return attr(el, NS.office, 'boolean-value') === 'true';
		case 'error': {
			const code = (attr(el, NS.office, 'string-value') || text).trim();
			return cellError(isErrorCode(code) ? code : '#VALUE!');
		}
		case 'string':
			return attr(el, NS.office, 'string-value') ?? text;
		default:
			return null;
	}
}

/** The cell of a `table:table-cell` element (without its style). */
export function readCell(el: Element, row: number, col: number): ReadCell {
	const { text, href } = cellText(el);
	let kind = attr(el, NS.office, 'value-type') as ValueKind;
	if (attr(el, NS.calcext, 'value-type') === 'error') kind = 'error';
	const cell: Cell = { value: typedValue(el, kind, text) };
	const out: ReadCell = { cell, kind };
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
					end: { row: row + Math.max(rows, 1) - 1, col: col + Math.max(cols, 1) - 1 },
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
