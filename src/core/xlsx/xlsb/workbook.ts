// The workbook part (`xl/workbook.bin`, [MS-XLSB] 2.1.7.61): sheets and their visibility, the
// date system, the active tab, calculation settings, structure protection, the supporting-link
// table that 3D references index (`BrtExternSheet`) and the defined names with their formulas.
import { quoteSheetName } from '../address';
import type { SheetState } from '../model';
import { RT } from './ids';
import { readBookProtection, readBookProtectionIso, type BookProtection } from './protection';
import { Cursor, readRecords } from './records';

export interface XlsbSheetEntry {
	name: string;
	relId: string | undefined;
	state: SheetState;
}

export interface XlsbName {
	name: string;
	/** Zero-based sheet the name is scoped to; absent for workbook names. */
	sheet?: number;
	hidden: boolean;
	builtin: boolean;
	/** A function name (`_xlfn.` future functions, macro and add-in names). */
	function: boolean;
	rgce: Uint8Array;
	extra: Uint8Array;
	comment?: string;
}

type SupportingLink = 'self' | 'same' | 'external' | 'addin';

export interface XlsbBook {
	sheets: XlsbSheetEntry[];
	names: XlsbName[];
	/** `XTI` entries: supporting link and the first and last sheet they span. */
	xti: { link: number; first: number; last: number }[];
	links: SupportingLink[];
	date1904: boolean;
	activeTab: number;
	calcMode?: 'manual';
	refMode?: 'R1C1';
	iterate?: { count: number; delta: number };
	fullCalcOnLoad: boolean;
	protection?: BookProtection;
}

const STATES: readonly SheetState[] = ['visible', 'hidden', 'veryHidden'];

/** `BrtName`. */
function readName(cursor: Cursor): XlsbName {
	const flags = cursor.u32();
	cursor.skip(1);
	const itab = cursor.u32();
	const name = cursor.wide();
	const rgce = cursor.bytes(cursor.u32());
	const extra = cursor.bytes(cursor.u32());
	const out: XlsbName = {
		name,
		hidden: (flags & 0x01) !== 0,
		builtin: (flags & 0x20) !== 0,
		function: (flags & 0x02) !== 0 || (flags & 0x20000) !== 0,
		rgce,
		extra,
	};
	if (itab !== 0xffffffff) out.sheet = itab;
	if (cursor.remaining >= 4) {
		const comment = cursor.nullableWide();
		if (comment) out.comment = comment;
	}
	return out;
}

/** Reads `xl/workbook.bin`. */
export function readBook(bytes: Uint8Array, part: string, maxRecords: number): XlsbBook {
	const book: XlsbBook = {
		sheets: [],
		names: [],
		xti: [],
		links: [],
		date1904: false,
		activeTab: 0,
		fullCalcOnLoad: false,
	};
	let bookViewSeen = false;
	for (const record of readRecords(bytes, part, maxRecords)) {
		const cursor = new Cursor(record.data, part);
		switch (record.type) {
			case RT.wbProp:
				book.date1904 = (cursor.u32() & 0x01) !== 0;
				break;
			case RT.bookView:
				if (bookViewSeen) break;
				bookViewSeen = true;
				cursor.skip(24);
				book.activeTab = cursor.u32();
				break;
			case RT.bundleSh: {
				const state = STATES[cursor.u32()] ?? 'visible';
				cursor.skip(4);
				const relId = cursor.nullableWide();
				book.sheets.push({ name: cursor.wide(), relId, state });
				break;
			}
			case RT.supSelf:
				book.links.push('self');
				break;
			case RT.supSame:
				book.links.push('same');
				break;
			case RT.supBookSrc:
				book.links.push('external');
				break;
			case RT.supAddin:
				book.links.push('addin');
				break;
			case RT.externSheet: {
				const count = cursor.u32();
				if (count * 12 > cursor.remaining) cursor.skip(cursor.remaining + 1);
				for (let i = 0; i < count; i++)
					book.xti.push({ link: cursor.u32(), first: cursor.i32(), last: cursor.i32() });
				break;
			}
			case RT.name:
				book.names.push(readName(cursor));
				break;
			case RT.calcProp: {
				cursor.skip(4);
				const auto = cursor.u32();
				const count = cursor.u32();
				const delta = cursor.f64();
				cursor.skip(4);
				const flags = cursor.u16();
				if (auto === 0) book.calcMode = 'manual';
				if ((flags & 0x02) === 0) book.refMode = 'R1C1'; // fRefA1
				if (flags & 0x04) book.iterate = { count, delta };
				book.fullCalcOnLoad = (flags & 0x01) !== 0;
				break;
			}
			case RT.bookProtection:
				book.protection = { ...readBookProtection(cursor), ...pick(book.protection) };
				break;
			case RT.bookProtectionIso: {
				const iso = readBookProtectionIso(cursor);
				book.protection = { ...book.protection, ...iso };
				break;
			}
		}
	}
	return book;
}

/** An earlier ISO record's agile hash survives a later legacy record. */
const pick = (protection: BookProtection | undefined) =>
	protection?.modernHash ? { modernHash: protection.modernHash } : {};

/** The sheet prefix an `XTI` names (`Sheet1`, `'My Sheet'`, `Sheet1:Sheet3`), or undefined. */
export function xtiPrefix(book: XlsbBook, ixti: number): string | undefined {
	const xti = book.xti[ixti];
	if (!xti || book.links[xti.link] !== 'self') return undefined;
	const first = book.sheets[xti.first]?.name;
	const last = book.sheets[xti.last]?.name;
	if (first === undefined || last === undefined) return undefined;
	if (first === last) return quoteSheetName(first);
	const joined = `${first}:${last}`;
	const plain = quoteSheetName(first) === first && quoteSheetName(last) === last;
	return plain ? joined : `'${joined.replace(/'/g, "''")}'`;
}

/** Whether an `XTI` points at this workbook (the link names are its own `BrtName` records). */
export const isLocalXti = (book: XlsbBook, ixti: number): boolean => {
	const xti = book.xti[ixti];
	return !!xti && (book.links[xti.link] === 'self' || book.links[xti.link] === 'same');
};
