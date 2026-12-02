import { MAX_COL, MAX_ROW, columnIndex } from '../address';
import type { Cell } from '../model';
import type { CellContext } from './sheet-data';

/** Reads complete, canonical scalar rows. The caller gives any remaining markup to the XML reader. */
export function readFastSheetRows(
	data: string,
	ctx: CellContext,
	accept: (row: number, cells: Map<number, Cell>) => void,
): number {
	// The normal reader owns XML variation and cell metadata. These patterns accept only the
	// common, unprefixed form with ASCII attributes and numeric XML text.
	const rowOpen = /[ \t\r\n]*<row r="([1-9]\d{0,6})"(?: spans="[1-9]\d{0,4}:[1-9]\d{0,4}")?>/y;
	const rowClose = /[ \t\r\n]*<\/row>/y;
	const cell =
		/[ \t\r\n]*<c r="([A-Z]{1,3})([1-9]\d{0,6})"(?: s="(\d{1,9})")?(?: t="([nsb])")?><v>([0-9.eE+-]{1,32})<\/v><\/c>/y;
	let offset = 0;
	while (offset < data.length) {
		rowOpen.lastIndex = offset;
		const open = rowOpen.exec(data);
		if (!open) break;
		const row = Number(open[1]) - 1;
		if (row > MAX_ROW) break;
		const cells = new Map<number, Cell>();
		cell.lastIndex = rowOpen.lastIndex;
		let cellEnd = cell.lastIndex;
		for (let match = cell.exec(data); match; match = cell.exec(data)) {
			const col = columnIndex(match[1] ?? '');
			const number = Number(match[5]);
			if (match[2] !== open[1] || col < 0 || col > MAX_COL || !Number.isFinite(number))
				return offset;
			const style = match[3] === undefined ? 0 : (ctx.xfMap[Number(match[3])] ?? 0);
			let value: Cell['value'] = number;
			if (match[4] === 's') {
				const shared = ctx.sharedStrings[number];
				if (!shared || shared.runs || shared.phonetic) return offset;
				value = shared.text;
			} else if (match[4] === 'b') {
				value = match[5] === '1';
			}
			cells.set(col, style ? { value, styleId: style } : { value });
			cellEnd = cell.lastIndex;
		}
		rowClose.lastIndex = cellEnd;
		if (!rowClose.test(data)) break;
		accept(row, cells);
		offset = rowClose.lastIndex;
	}
	return offset;
}
