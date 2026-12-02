// Single-pass charCode streaming scanner for `<sheetData>...</sheetData>` XML slices.
// Parses `<row>`, `<c>`, `<f>`, `<v>`, and plain `<is><t>` directly into the Worksheet model with
// zero LiteElement / AttrList / childNodes allocations. Any unexpected markup (comments, CDATA,
// PIs, nested xmlns, prefixed tags, rich inline strings, unknown children, malformed entities)
// throws LiteDeclinedError so the caller falls back cleanly to the standard reader.
import { type CellRange, parseAddress, parseRange } from '../address';
import { compileFormulaTemplate, type FormulaTemplate } from '../formula/transform';
import {
	cellError,
	isErrorCode,
	type Cell,
	type DataTable,
	type RowInfo,
	type Worksheet,
} from '../model';
import { LiteDeclinedError } from '../../xml/index';
import { richError } from '../rich-values';
import { isoToSerial } from './dates';
import { stripFuturePrefixes } from './formula-text';
import { markSpills, type CellContext, type DynamicAnchor } from './sheet-data';
import { decodeEscapes } from './xml-util';

interface SharedMaster {
	row: number;
	col: number;
	formula: string;
	template?: FormulaTemplate;
}

const TYPE_N = 0;
const TYPE_S = 1;
const TYPE_STR = 2;
const TYPE_B = 3;
const TYPE_E = 4;
const TYPE_D = 5;
const TYPE_INLINE = 6;

const ENTITIES: ReadonlyMap<string, string> = new Map([
	['amp', '&'],
	['lt', '<'],
	['gt', '>'],
	['quot', '"'],
	['apos', "'"],
]);
const ENTITY_RE = /&(?:(?:#x([0-9A-Fa-f]+)|#([0-9]+)|([A-Za-z]+));)?/g;
const ATTR_SPACE_RE = /[\t\n\r]/g;

function decline(): never {
	throw new LiteDeclinedError();
}

const isWs = (c: number): boolean => c === 32 || c === 9 || c === 10 || c === 13;

function skipWs(s: string, pos: number, n: number): number {
	while (pos < n && isWs(s.charCodeAt(pos))) pos++;
	return pos;
}

function decodeEntities(text: string): string {
	if (text.indexOf('&') < 0) return text;
	let ok = true;
	const out = text.replace(
		ENTITY_RE,
		(all, hex: string | undefined, dec: string | undefined, name: string | undefined) => {
			if (name !== undefined) {
				const value = ENTITIES.get(name);
				if (value === undefined) ok = false;
				return value ?? all;
			}
			if (hex !== undefined || dec !== undefined) {
				const code = hex !== undefined ? Number.parseInt(hex, 16) : Number(dec);
				if (
					!(code > 0 && code <= 0x10ffff) ||
					(code >= 0xd800 && code <= 0xdfff) ||
					(code < 0x20 && code !== 0x9 && code !== 0xa && code !== 0xd)
				) {
					ok = false;
					return all;
				}
				return String.fromCodePoint(code);
			}
			ok = false;
			return all;
		},
	);
	if (!ok) decline();
	return out;
}

function sliceAttrValue(s: string, start: number, end: number): string {
	const raw = s.slice(start, end);
	const normalized =
		raw.indexOf('\t') >= 0 || raw.indexOf('\n') >= 0 || raw.indexOf('\r') >= 0
			? raw.replace(ATTR_SPACE_RE, ' ')
			: raw;
	return decodeEntities(normalized);
}

/** Parses a non-negative ASCII integer from `s[start..end)`; returns `-1` if not plain digits. */
function parseUint(s: string, start: number, end: number): number {
	if (start >= end) return -1;
	let val = 0;
	for (let i = start; i < end; i++) {
		const d = s.charCodeAt(i) - 48;
		if (d < 0 || d > 9) return -1;
		val = val * 10 + d;
	}
	return val;
}

function parseNumSlice(s: string, start: number, end: number): number | undefined {
	const u = parseUint(s, start, end);
	if (u >= 0) return u;
	const text = sliceAttrValue(s, start, end).trim();
	if (text === '') return undefined;
	const n = Number(text);
	return Number.isFinite(n) ? n : undefined;
}

function parseBoolSlice(s: string, start: number, end: number): boolean {
	const len = end - start;
	if (len === 1) return s.charCodeAt(start) === 49; /* '1' */
	if (len === 4) {
		const c0 = s.charCodeAt(start) | 32;
		const c1 = s.charCodeAt(start + 1) | 32;
		const c2 = s.charCodeAt(start + 2) | 32;
		const c3 = s.charCodeAt(start + 3) | 32;
		return c0 === 116 && c1 === 114 && c2 === 117 && c3 === 101; /* true */
	}
	const val = sliceAttrValue(s, start, end);
	return val === '1' || val.toLowerCase() === 'true';
}

function eqSlice(s: string, start: number, end: number, lit: string): boolean {
	const len = lit.length;
	if (end - start !== len) return false;
	for (let i = 0; i < len; i++) {
		if (s.charCodeAt(start + i) !== lit.charCodeAt(i)) return false;
	}
	return true;
}

function isXmlnsName(s: string, start: number, end: number): boolean {
	const len = end - start;
	if (len < 5) return false;
	if (
		s.charCodeAt(start) !== 120 ||
		s.charCodeAt(start + 1) !== 109 ||
		s.charCodeAt(start + 2) !== 108 ||
		s.charCodeAt(start + 3) !== 110 ||
		s.charCodeAt(start + 4) !== 115
	)
		return false;
	return len === 5 || s.charCodeAt(start + 5) === 58; /* : */
}

/** Allocation-free A1 address parser; writes 0-based row/col into `out` and returns success. */
function parseCellRefFast(
	s: string,
	start: number,
	end: number,
	out: { row: number; col: number },
): boolean {
	let i = start;
	let col = 0;
	let letters = 0;
	while (i < end) {
		const c = s.charCodeAt(i);
		const upper = c >= 97 && c <= 122 ? c - 32 : c;
		if (upper < 65 || upper > 90) break;
		col = col * 26 + (upper - 64);
		letters++;
		i++;
	}
	if (letters === 0 || letters > 3 || col > 16_384 || i >= end) return false;
	let row = 0;
	while (i < end) {
		const d = s.charCodeAt(i) - 48;
		if (d < 0 || d > 9) return false;
		row = row * 10 + d;
		i++;
	}
	if (row < 1 || row > 1_048_576) return false;
	out.row = row - 1;
	out.col = col - 1;
	return true;
}

/** Reads an attribute's `= "..."` value bounds; declines on malformed syntax or `<` in value. */
function readAttrValue(
	s: string,
	pos: number,
	n: number,
): [valStart: number, valEnd: number, next: number] {
	pos = skipWs(s, pos, n);
	if (pos >= n || s.charCodeAt(pos) !== 61 /* = */) decline();
	pos = skipWs(s, pos + 1, n);
	if (pos >= n) decline();
	const quote = s.charCodeAt(pos);
	if (quote !== 34 /* " */ && quote !== 39 /* ' */) decline();
	const valStart = pos + 1;
	const valEnd = s.indexOf(quote === 34 ? '"' : "'", valStart);
	if (valEnd < 0) decline();
	const lt = s.indexOf('<', valStart);
	if (lt >= 0 && lt < valEnd) decline();
	return [valStart, valEnd, valEnd + 1];
}

function readAttrNameEnd(s: string, pos: number, n: number): number {
	const start = pos;
	while (pos < n) {
		const c = s.charCodeAt(pos);
		if (c === 61 /* = */ || isWs(c) || c === 62 /* > */ || c === 47 /* / */) break;
		pos++;
	}
	if (pos === start) decline();
	return pos;
}

function checkCloseTag(s: string, pos: number, n: number, name: string): number {
	// pos points at '<' of '</name>'
	if (pos + 2 + name.length >= n || s.charCodeAt(pos + 1) !== 47 /* / */) decline();
	const nameStart = pos + 2;
	for (let i = 0; i < name.length; i++) {
		if (s.charCodeAt(nameStart + i) !== name.charCodeAt(i)) decline();
	}
	let end = skipWs(s, nameStart + name.length, n);
	if (end >= n || s.charCodeAt(end) !== 62 /* > */) decline();
	return end + 1;
}

/**
 * Single-pass streaming scanner for `<sheetData>` contents. Populates `sheet.rows`,
 * `sheet.rowInfo`, `sheet.dataTables`, and spill markers identically to {@link readSheetData}.
 */
export function readSheetDataFast(xmlSlice: string, ctx: CellContext, sheet: Worksheet): void {
	const s =
		xmlSlice.indexOf('\r') >= 0 ||
		xmlSlice.indexOf('\u0085') >= 0 ||
		xmlSlice.indexOf('\u2028') >= 0 ||
		xmlSlice.indexOf('\u2029') >= 0
			? xmlSlice.replace(/\r[\n\u0085]/g, '\n').replace(/[\r\u0085\u2028\u2029]/g, '\n')
			: xmlSlice;
	const n = s.length;
	const xfMap = ctx.xfMap;
	const sharedStrings = ctx.sharedStrings;
	const dynamicCells = ctx.dynamicCells;
	const masters = new Map<string, SharedMaster>();
	const anchors: DynamicAnchor[] = [];
	const addr = { row: 0, col: 0 };
	let rowIndex = -1;
	let pos = 0;

	while (pos < n) {
		pos = skipWs(s, pos, n);
		if (pos >= n) break;
		if (s.charCodeAt(pos) !== 60 /* < */) decline();
		// Expect `<row`
		if (
			pos + 4 >= n ||
			s.charCodeAt(pos + 1) !== 114 /* r */ ||
			s.charCodeAt(pos + 2) !== 111 /* o */ ||
			s.charCodeAt(pos + 3) !== 119 /* w */
		) {
			decline();
		}
		pos += 4;
		const afterRowName = s.charCodeAt(pos);
		if (!isWs(afterRowName) && afterRowName !== 62 /* > */ && afterRowName !== 47 /* / */) {
			decline();
		}

		// Parse <row> attributes
		let rowNumAttr = -1;
		let hasRowNum = false;
		let rowHt: number | undefined;
		let rowCustomHeight = false;
		let rowHidden = false;
		let rowCustomFormat = false;
		let rowStyleAttr: number | undefined;
		let rowOutline = 0;
		let rowCollapsed = false;
		let rowThickTop = false;
		let rowThickBot = false;
		let rowSelfClosing = false;

		while (pos < n) {
			pos = skipWs(s, pos, n);
			if (pos >= n) decline();
			const ch = s.charCodeAt(pos);
			if (ch === 62 /* > */) {
				pos++;
				break;
			}
			if (ch === 47 /* / */) {
				if (pos + 1 >= n || s.charCodeAt(pos + 1) !== 62 /* > */) decline();
				rowSelfClosing = true;
				pos += 2;
				break;
			}
			const nameStart = pos;
			const nameEnd = readAttrNameEnd(s, pos, n);
			if (isXmlnsName(s, nameStart, nameEnd)) decline();
			const [vStart, vEnd, nextPos] = readAttrValue(s, nameEnd, n);
			pos = nextPos;
			const nameLen = nameEnd - nameStart;
			const c0 = s.charCodeAt(nameStart);
			if (nameLen === 1) {
				if (c0 === 114 /* r */) {
					const rVal = parseNumSlice(s, vStart, vEnd);
					if (rVal !== undefined) {
						rowNumAttr = rVal;
						hasRowNum = true;
					}
				} else if (c0 === 115 /* s */) {
					rowStyleAttr = parseNumSlice(s, vStart, vEnd);
				}
			} else if (nameLen === 2 && c0 === 104 /* h */ && s.charCodeAt(nameStart + 1) === 116) {
				rowHt = parseNumSlice(s, vStart, vEnd);
			} else if (nameLen === 6 && eqSlice(s, nameStart, nameEnd, 'hidden')) {
				rowHidden = parseBoolSlice(s, vStart, vEnd);
			} else if (nameLen === 12 && eqSlice(s, nameStart, nameEnd, 'customHeight')) {
				rowCustomHeight = parseBoolSlice(s, vStart, vEnd);
			} else if (nameLen === 12 && eqSlice(s, nameStart, nameEnd, 'customFormat')) {
				rowCustomFormat = parseBoolSlice(s, vStart, vEnd);
			} else if (nameLen === 12 && eqSlice(s, nameStart, nameEnd, 'outlineLevel')) {
				rowOutline = parseNumSlice(s, vStart, vEnd) ?? 0;
			} else if (nameLen === 9 && eqSlice(s, nameStart, nameEnd, 'collapsed')) {
				rowCollapsed = parseBoolSlice(s, vStart, vEnd);
			} else if (nameLen === 8 && eqSlice(s, nameStart, nameEnd, 'thickTop')) {
				rowThickTop = parseBoolSlice(s, vStart, vEnd);
			} else if (nameLen === 8 && eqSlice(s, nameStart, nameEnd, 'thickBot')) {
				rowThickBot = parseBoolSlice(s, vStart, vEnd);
			}
		}

		rowIndex = hasRowNum ? rowNumAttr - 1 : rowIndex + 1;
		if (
			rowHt !== undefined ||
			rowCustomHeight ||
			rowHidden ||
			rowCustomFormat ||
			rowOutline ||
			rowCollapsed ||
			rowThickTop ||
			rowThickBot
		) {
			const info: RowInfo = {};
			if (rowHt !== undefined) info.height = rowHt;
			if (rowCustomHeight) info.customHeight = true;
			if (rowHidden) info.hidden = true;
			if (rowCustomFormat && rowStyleAttr !== undefined) {
				const sid = xfMap[rowStyleAttr] ?? 0;
				if (sid) info.styleId = sid;
			}
			if (rowOutline) info.outlineLevel = rowOutline;
			if (rowCollapsed) info.collapsed = true;
			if (rowThickTop) info.thickTop = true;
			if (rowThickBot) info.thickBot = true;
			if (Object.keys(info).length) sheet.rowInfo.set(rowIndex, info);
		}

		if (rowSelfClosing) continue;

		// Parse <c> elements inside <row>
		let colIndex = -1;
		let cells: Map<number, Cell> | undefined;

		for (;;) {
			pos = skipWs(s, pos, n);
			if (pos >= n || s.charCodeAt(pos) !== 60 /* < */) decline();
			if (s.charCodeAt(pos + 1) === 47 /* / */) {
				pos = checkCloseTag(s, pos, n, 'row');
				break;
			}
			// Expect `<c`
			if (pos + 2 >= n || s.charCodeAt(pos + 1) !== 99 /* c */) decline();
			pos += 2;
			const afterC = s.charCodeAt(pos);
			if (!isWs(afterC) && afterC !== 62 /* > */ && afterC !== 47 /* / */) decline();

			let hasRef = false;
			let cellRow = rowIndex;
			let cellCol = 0;
			let cellStyleIdx = -1;
			let cellType = TYPE_N;
			let cellCm: number | undefined;
			let cellVm: number | undefined;
			let cellSelfClosing = false;

			while (pos < n) {
				pos = skipWs(s, pos, n);
				if (pos >= n) decline();
				const ch = s.charCodeAt(pos);
				if (ch === 62 /* > */) {
					pos++;
					break;
				}
				if (ch === 47 /* / */) {
					if (pos + 1 >= n || s.charCodeAt(pos + 1) !== 62 /* > */) decline();
					cellSelfClosing = true;
					pos += 2;
					break;
				}
				const nameStart = pos;
				const nameEnd = readAttrNameEnd(s, pos, n);
				if (isXmlnsName(s, nameStart, nameEnd)) decline();
				const [vStart, vEnd, nextPos] = readAttrValue(s, nameEnd, n);
				pos = nextPos;
				const nameLen = nameEnd - nameStart;
				const c0 = s.charCodeAt(nameStart);
				if (nameLen === 1) {
					if (c0 === 114 /* r */) {
						if (parseCellRefFast(s, vStart, vEnd, addr)) {
							cellRow = addr.row;
							cellCol = addr.col;
							hasRef = true;
						} else {
							const parsed = parseAddress(sliceAttrValue(s, vStart, vEnd));
							if (parsed) {
								cellRow = parsed.row;
								cellCol = parsed.col;
								hasRef = true;
							}
						}
					} else if (c0 === 115 /* s */) {
						const sv = parseUint(s, vStart, vEnd);
						cellStyleIdx = sv >= 0 ? sv : (parseNumSlice(s, vStart, vEnd) ?? -1);
					} else if (c0 === 116 /* t */) {
						const vLen = vEnd - vStart;
						if (vLen === 1) {
							const tc = s.charCodeAt(vStart);
							if (tc === 115 /* s */) cellType = TYPE_S;
							else if (tc === 110 /* n */) cellType = TYPE_N;
							else if (tc === 98 /* b */) cellType = TYPE_B;
							else if (tc === 101 /* e */) cellType = TYPE_E;
							else if (tc === 100 /* d */) cellType = TYPE_D;
						} else if (vLen === 3 && eqSlice(s, vStart, vEnd, 'str')) {
							cellType = TYPE_STR;
						} else if (vLen === 9 && eqSlice(s, vStart, vEnd, 'inlineStr')) {
							cellType = TYPE_INLINE;
						}
					}
				} else if (nameLen === 2) {
					const c1 = s.charCodeAt(nameStart + 1);
					if (c0 === 99 /* c */ && c1 === 109 /* m */) {
						cellCm = parseNumSlice(s, vStart, vEnd);
					} else if (c0 === 118 /* v */ && c1 === 109 /* m */) {
						cellVm = parseNumSlice(s, vStart, vEnd);
					}
				}
			}

			colIndex = hasRef ? cellCol : colIndex + 1;
			const row = hasRef ? cellRow : rowIndex;
			const styleId = cellStyleIdx >= 0 ? xfMap[cellStyleIdx] : undefined;

			// Child slots of <c>
			let hasV = false;
			let vTextStart = 0;
			let vTextEnd = 0;
			let hasInlineText = false;
			let inlineText = '';
			let hasF = false;
			let fKind = 'normal';
			let fSi = '';
			let fRef = '';
			let fR1: string | undefined;
			let fR2: string | undefined;
			let fDt2D = false;
			let fDtr = false;
			let fDel1 = false;
			let fDel2 = false;
			let fText = '';

			if (!cellSelfClosing) {
				for (;;) {
					pos = skipWs(s, pos, n);
					if (pos >= n || s.charCodeAt(pos) !== 60 /* < */) decline();
					if (s.charCodeAt(pos + 1) === 47 /* / */) {
						pos = checkCloseTag(s, pos, n, 'c');
						break;
					}
					const tagChar = s.charCodeAt(pos + 1);
					if (tagChar === 118 /* v */) {
						pos += 2;
						const afterV = s.charCodeAt(pos);
						if (!isWs(afterV) && afterV !== 62 && afterV !== 47) decline();
						let vSelf = false;
						while (pos < n) {
							pos = skipWs(s, pos, n);
							const ch = s.charCodeAt(pos);
							if (ch === 62) {
								pos++;
								break;
							}
							if (ch === 47) {
								if (s.charCodeAt(pos + 1) !== 62) decline();
								vSelf = true;
								pos += 2;
								break;
							}
							const ns = pos;
							const ne = readAttrNameEnd(s, pos, n);
							if (isXmlnsName(s, ns, ne)) decline();
							const [, , np] = readAttrValue(s, ne, n);
							pos = np;
						}
						if (vSelf) {
							if (!hasV) {
								hasV = true;
								vTextStart = pos;
								vTextEnd = pos;
							}
						} else {
							const lt = s.indexOf('<', pos);
							if (lt < 0) decline();
							if (!hasV) {
								hasV = true;
								vTextStart = pos;
								vTextEnd = lt;
							}
							pos = checkCloseTag(s, lt, n, 'v');
						}
					} else if (tagChar === 102 /* f */) {
						pos += 2;
						const afterF = s.charCodeAt(pos);
						if (!isWs(afterF) && afterF !== 62 && afterF !== 47) decline();
						const takeF = !hasF;
						let fSelf = false;
						while (pos < n) {
							pos = skipWs(s, pos, n);
							const ch = s.charCodeAt(pos);
							if (ch === 62) {
								pos++;
								break;
							}
							if (ch === 47) {
								if (s.charCodeAt(pos + 1) !== 62) decline();
								fSelf = true;
								pos += 2;
								break;
							}
							const ns = pos;
							const ne = readAttrNameEnd(s, pos, n);
							if (isXmlnsName(s, ns, ne)) decline();
							const [vs, ve, np] = readAttrValue(s, ne, n);
							pos = np;
							if (!takeF) continue;
							const nl = ne - ns;
							if (nl === 1 && s.charCodeAt(ns) === 116 /* t */) {
								fKind = sliceAttrValue(s, vs, ve);
							} else if (nl === 2) {
								const a0 = s.charCodeAt(ns);
								const a1 = s.charCodeAt(ns + 1);
								if (a0 === 115 && a1 === 105 /* si */) fSi = sliceAttrValue(s, vs, ve);
								else if (a0 === 114 && a1 === 49 /* r1 */) fR1 = sliceAttrValue(s, vs, ve);
								else if (a0 === 114 && a1 === 50 /* r2 */) fR2 = sliceAttrValue(s, vs, ve);
							} else if (nl === 3) {
								if (eqSlice(s, ns, ne, 'ref')) fRef = sliceAttrValue(s, vs, ve);
								else if (eqSlice(s, ns, ne, 'dtr')) fDtr = parseBoolSlice(s, vs, ve);
							} else if (nl === 4) {
								if (eqSlice(s, ns, ne, 'dt2D')) fDt2D = parseBoolSlice(s, vs, ve);
								else if (eqSlice(s, ns, ne, 'del1')) fDel1 = parseBoolSlice(s, vs, ve);
								else if (eqSlice(s, ns, ne, 'del2')) fDel2 = parseBoolSlice(s, vs, ve);
							}
						}
						if (fSelf) {
							if (takeF) {
								hasF = true;
								fText = '';
							}
						} else {
							const lt = s.indexOf('<', pos);
							if (lt < 0) decline();
							if (takeF) {
								hasF = true;
								fText = decodeEntities(s.slice(pos, lt));
							}
							pos = checkCloseTag(s, lt, n, 'f');
						}
					} else if (tagChar === 105 /* i */ && s.charCodeAt(pos + 2) === 115 /* s */) {
						pos += 3;
						const afterIs = s.charCodeAt(pos);
						if (!isWs(afterIs) && afterIs !== 62 && afterIs !== 47) decline();
						let isSelf = false;
						while (pos < n) {
							pos = skipWs(s, pos, n);
							const ch = s.charCodeAt(pos);
							if (ch === 62) {
								pos++;
								break;
							}
							if (ch === 47) {
								if (s.charCodeAt(pos + 1) !== 62) decline();
								isSelf = true;
								pos += 2;
								break;
							}
							const ns = pos;
							const ne = readAttrNameEnd(s, pos, n);
							if (isXmlnsName(s, ns, ne)) decline();
							const [, , np] = readAttrValue(s, ne, n);
							pos = np;
						}
						if (isSelf) {
							if (!hasInlineText) {
								hasInlineText = true;
								inlineText = '';
							}
						} else {
							// Fast-path plain `<is><t ...>text</t></is>`; decline on `<r>`, `<rPh>`, etc.
							pos = skipWs(s, pos, n);
							if (s.charCodeAt(pos) === 60 && s.charCodeAt(pos + 1) === 47) {
								pos = checkCloseTag(s, pos, n, 'is');
								if (!hasInlineText) {
									hasInlineText = true;
									inlineText = '';
								}
							} else if (s.charCodeAt(pos) === 60 && s.charCodeAt(pos + 1) === 116 /* t */) {
								pos += 2;
								const afterT = s.charCodeAt(pos);
								if (!isWs(afterT) && afterT !== 62 && afterT !== 47) decline();
								let tSelf = false;
								while (pos < n) {
									pos = skipWs(s, pos, n);
									const ch = s.charCodeAt(pos);
									if (ch === 62) {
										pos++;
										break;
									}
									if (ch === 47) {
										if (s.charCodeAt(pos + 1) !== 62) decline();
										tSelf = true;
										pos += 2;
										break;
									}
									const ns = pos;
									const ne = readAttrNameEnd(s, pos, n);
									if (isXmlnsName(s, ns, ne)) decline();
									const [, , np] = readAttrValue(s, ne, n);
									pos = np;
								}
								let tContent = '';
								if (!tSelf) {
									const lt = s.indexOf('<', pos);
									if (lt < 0) decline();
									tContent = decodeEscapes(decodeEntities(s.slice(pos, lt)));
									pos = checkCloseTag(s, lt, n, 't');
								}
								pos = skipWs(s, pos, n);
								pos = checkCloseTag(s, pos, n, 'is');
								if (!hasInlineText) {
									hasInlineText = true;
									inlineText = tContent;
								}
							} else {
								decline();
							}
						}
					} else {
						decline();
					}
				}
			}

			// Build Cell
			const cell: Cell = { value: null };
			if (styleId) cell.styleId = styleId;

			if (cellType === TYPE_N) {
				if (hasV && vTextEnd > vTextStart) {
					const rawV = decodeEntities(s.slice(vTextStart, vTextEnd));
					if (rawV.trim() !== '') {
						const numVal = Number(rawV);
						cell.value = Number.isFinite(numVal) ? numVal : rawV;
					}
				}
			} else if (cellType === TYPE_S) {
				if (hasV) {
					const idx = parseUint(s, vTextStart, vTextEnd);
					const entry =
						idx >= 0
							? sharedStrings[idx]
							: sharedStrings[Number(decodeEntities(s.slice(vTextStart, vTextEnd)))];
					if (entry) {
						cell.value = entry.text;
						if (entry.runs) cell.richText = entry.runs.map((run) => ({ ...run }));
						if (entry.phonetic) cell.phonetic = structuredClone(entry.phonetic);
					} else {
						ctx.warn('A cell refers to a missing shared string.');
					}
				}
			} else if (cellType === TYPE_STR) {
				if (hasV) {
					cell.value = decodeEscapes(decodeEntities(s.slice(vTextStart, vTextEnd)));
				}
			} else if (cellType === TYPE_B) {
				if (hasV) {
					const trimmed = decodeEntities(s.slice(vTextStart, vTextEnd)).trim();
					cell.value = trimmed === '1' || trimmed.toLowerCase() === 'true';
				}
			} else if (cellType === TYPE_E) {
				if (hasV) {
					const code = decodeEntities(s.slice(vTextStart, vTextEnd)).trim();
					cell.value = cellError(isErrorCode(code) ? code : '#VALUE!');
				}
			} else if (cellType === TYPE_D) {
				if (hasV) {
					const rawV = decodeEntities(s.slice(vTextStart, vTextEnd));
					const serial = isoToSerial(rawV, ctx.date1904);
					if (serial === undefined) ctx.warn(`Unreadable date cell value "${rawV}".`);
					else cell.value = serial;
				}
			} else if (cellType === TYPE_INLINE) {
				if (hasInlineText) cell.value = inlineText;
			}

			const dynamic = cellCm !== undefined && (dynamicCells?.has(cellCm) ?? false);
			if (cellCm !== undefined && !dynamic) cell.cellMetadata = cellCm;
			if (cellVm !== undefined) {
				cell.valueMetadata = cellVm;
				const error = richError(ctx.richValues, cellVm);
				if (error) cell.value = cellError(error);
			}

			if (hasF) {
				if (dynamic) cell.dynamicArray = true;
				else if (fKind !== 'array') cell.legacyFormula = true;
				const text = stripFuturePrefixes(fText);
				if (fKind === 'shared') {
					if (text.trim()) {
						masters.set(fSi, { row, col: colIndex, formula: text });
						cell.formula = text;
					} else {
						const master = masters.get(fSi);
						if (!master) {
							ctx.warn(
								'A shared formula refers to a missing master cell; its formula was dropped.',
							);
						} else {
							const template = (master.template ??= compileFormulaTemplate(master.formula));
							cell.formula = template.translate(row - master.row, colIndex - master.col);
						}
					}
				} else if (fKind === 'dataTable') {
					delete cell.legacyFormula;
					const ref = parseRange(fRef);
					if (ref && fR1) {
						const table: DataTable = { ref, r1: fR1 };
						if (fR2) table.r2 = fR2;
						if (fDt2D) table.dt2D = true;
						if (fDtr) table.dtr = true;
						if (fDel1) table.del1 = true;
						if (fDel2) table.del2 = true;
						(sheet.dataTables ??= []).push(table);
					} else {
						ctx.warn(
							'A what-if data table formula could not be read; its cached values were kept.',
						);
					}
				} else if (text.trim()) {
					cell.formula = text;
					if (fKind === 'array') {
						const range: CellRange | undefined = parseRange(fRef);
						if (dynamic) {
							if (range) anchors.push({ row, col: colIndex, range });
						} else if (range) {
							cell.arrayRange = range;
						}
					}
				}
			}

			if (cell.formula === undefined) {
				delete cell.legacyFormula;
				delete cell.dynamicArray;
			}
			if (cell.value === null && !cell.formula) {
				if (styleId === undefined) continue;
				cell.styleId = styleId;
			}

			if (row !== rowIndex) {
				let other = sheet.rows.get(row);
				if (!other) sheet.rows.set(row, (other = new Map()));
				other.set(colIndex, cell);
				continue;
			}
			if (!cells) {
				cells = sheet.rows.get(rowIndex);
				if (!cells) {
					cells = new Map();
					sheet.rows.set(rowIndex, cells);
				}
			}
			cells.set(colIndex, cell);
		}
	}

	markSpills(sheet, anchors);
}
