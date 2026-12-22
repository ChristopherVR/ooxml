import { MAX_COL, MAX_ROW } from '../address';
import type { CellRange } from '../model';
import { RT } from './ids';
import type { XlsbRecord } from './records';
import type { CellRecordChanges } from './write-offsets';
import { binaryRecord, recordBytes, recordStart } from './write-record';
import { view } from './write-style-pool';

function refuse(): never {
	throw new Error('These merged cells cannot be preserved in an Excel Binary Workbook copy.');
}

const BEGIN = 177;
const END = 178;
const AC_END = 38;
/** What the worksheet grammar ([MS-XLSB] 2.1.7.62) puts between the cell table and MERGECELLS.
 * An AutoFilter is skipped as a whole. Anything else there keeps a first merge from being added. */
const BEFORE = new Set<number>([663, RT.sheetProtection, RT.sheetProtectionIso]);
/** The records that can come directly after MERGECELLS, by number: BrtPhoneticInfo, conditional
 * formats, validations, links, page settings, breaks, names, watches, ignored errors, smart tags,
 * drawings, background, objects, controls, web items, tables, future records and BrtEndSheet. */
const AFTER = new Set<number>([
	537, 461, 573, 494, 477, 476, 478, 479, 392, 394, 625, 605, 648, 594, 550, 551, 552, 562, 638,
	643, 554, 660, 35, 130,
]);

function insertionPoint(input: readonly XlsbRecord[]): number {
	let i = input.findIndex(({ type }) => type === RT.endSheetData) + 1;
	if (!i) refuse();
	for (; i < input.length; i++) {
		const { type } = input[i]!;
		if (AFTER.has(type)) return i;
		if (type === RT.beginAFilter) {
			i = input.findIndex((item, at) => at > i && item.type === RT.endAFilter);
			if (i < 0) refuse();
			continue;
		}
		// The revision id of the first link or of the sheet's end stands in a wrapper before it.
		if (type === RT.acBegin) {
			const end = input.findIndex((item, at) => at > i && item.type === AC_END);
			if (end > i && end - i <= 2 && AFTER.has(input[end + 1]?.type ?? -1)) return i;
			refuse();
		}
		if (!BEFORE.has(type)) refuse();
	}
	return refuse();
}

/** Replace the whole MERGECELLS collection, or add or remove it. Runs after the cell table. */
export function patchMerges(
	input: readonly XlsbRecord[],
	bytes: Uint8Array,
	edits: CellRecordChanges,
	merges: readonly CellRange[],
	max: number,
): void {
	const chunks = merges.map(({ start, end }) => {
		for (const [low, high, limit] of [
			[start.row, end.row, MAX_ROW],
			[start.col, end.col, MAX_COL],
		] as const)
			if (![low, high].every(Number.isInteger) || low < 0 || low > high || high > limit) refuse();
		const { bytes: out, data } = binaryRecord(RT.mergeCell, 16);
		data.setUint32(0, start.row, true);
		data.setUint32(4, end.row, true);
		data.setUint32(8, start.col, true);
		data.setUint32(12, end.col, true);
		return out;
	});
	if (chunks.length) {
		const head = binaryRecord(BEGIN, 4);
		head.data.setUint32(0, merges.length, true);
		chunks.unshift(head.bytes);
		chunks.push(binaryRecord(END, 0).bytes);
	}
	if (input.length + chunks.length > max) refuse();
	const begin = input.findIndex(({ type }) => type === BEGIN);
	const end = input.findIndex(({ type }) => type === END);
	if (begin < 0 && end < 0 && !input.some(({ type }) => type === RT.mergeCell)) {
		if (!chunks.length) return;
		const at = recordStart(input, bytes, insertionPoint(input));
		edits.replace(at, at, recordBytes(chunks));
		return;
	}
	const inside = input.slice(begin + 1, end);
	if (
		begin < 0 ||
		end <= begin ||
		begin < input.findIndex(({ type }) => type === RT.endSheetData) ||
		inside.some(({ type, data }) => type !== RT.mergeCell || data.length !== 16) ||
		input[begin]!.data.length !== 4 ||
		view(input[begin]!.data).getUint32(0, true) !== inside.length ||
		input.filter(({ type }) => [BEGIN, END, RT.mergeCell].includes(type)).length !==
			inside.length + 2
	)
		refuse();
	edits.replace(
		recordStart(input, bytes, begin),
		recordStart(input, bytes, end + 1),
		recordBytes(chunks),
	);
}
