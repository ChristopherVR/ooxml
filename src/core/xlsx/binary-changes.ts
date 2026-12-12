import { deepEqual } from '../opc/model-equality';
import type { Cell, CellValue, Workbook, Worksheet } from './model';

function refuse(): never {
	throw new Error(
		'These changes cannot be saved in the original binary format. Keep the original file and save a converted copy.',
	);
}

function metadata({
	sheets: _sheets,
	warnings: _warnings,
	activeSheet: _tab,
	valuesStale: _stale,
	fullCalcOnLoad: _recalc,
	...properties
}: Workbook) {
	return properties;
}

function properties(
	{ value: _value, styleId, richText, phonetic, ...rest }: Cell,
	binary: boolean,
	text: boolean,
) {
	if (!binary) return { ...rest, styleId, richText, phonetic };
	return text ? rest : { ...rest, richText, phonetic };
}

function plain(cell: Cell): boolean {
	return !cell.styleId && Object.keys(cell).every((key) => key === 'value' || key === 'styleId');
}

export interface BinaryChange {
	tab: number;
	row: number;
	col: number;
	value: CellValue;
	added?: true;
	/** Model style to resolve against the original record's XF. */
	styleId?: number;
	styleOnly?: true;
	/** Retain the original string's formatting on an ordinary text edit. */
	formatted?: Pick<Cell, 'richText' | 'phonetic'>;
}

/** Multiple binary styles can collapse to one display style. Never choose
 * between different source records on the basis of appearance alone. */
export function binaryStyleMap(xfs: readonly number[]): ReadonlyMap<number, number> {
	const indexes = new Map<number, number>();
	for (const [xf, id] of xfs.entries()) indexes.set(id, indexes.has(id) ? -1 : xf);
	return indexes;
}

/** Keep the original formula records and their caches. Only changed scalar values
 * reach the writer. The writer must still check the record in the original file. */
function planSheet(
	tab: number,
	before: Worksheet,
	after: Worksheet,
	edits: BinaryChange[],
	mode: 'existing' | 'xls' | 'xlsb',
): void {
	const { rows: previous, ...oldMeta } = before;
	const { rows, ...newMeta } = after;
	if (!deepEqual(oldMeta, newMeta) || (mode !== 'xlsb' && previous.size !== rows.size)) refuse();
	for (const [row, original] of previous) {
		const cells = rows.get(row);
		if ((!cells && mode !== 'xlsb') || (mode === 'existing' && original.size !== cells?.size))
			refuse();
		for (const [col, old] of original) {
			const cell = cells?.get(col);
			if (!cell) {
				// Clearing the last value can prune both the cell and its row from the grid.
				// BIFF12 keeps the row and an explicit blank in the same position.
				if (mode !== 'xlsb' || !plain(old)) refuse();
				edits.push({ tab, row, col, value: null });
				continue;
			}
			const text =
				mode === 'xlsb' &&
				old.formula === undefined &&
				typeof old.value === 'string' &&
				typeof cell.value === 'string' &&
				old.value !== cell.value &&
				!!(old.richText || old.phonetic);
			if (
				!deepEqual(properties(old, mode === 'xlsb', text), properties(cell, mode === 'xlsb', text))
			)
				refuse();
			const styleId =
				mode === 'xlsb' && old.styleId !== cell.styleId ? (cell.styleId ?? 0) : undefined;
			if (old.formula !== undefined || deepEqual(cell.value, old.value)) {
				if (styleId !== undefined)
					edits.push({ tab, row, col, value: cell.value, styleId, styleOnly: true });
				continue;
			}
			if (old.arrayRange || old.legacyFormula || old.dynamicArray) refuse();
			const edit: BinaryChange = { tab, row, col, value: cell.value };
			if (styleId !== undefined) edit.styleId = styleId;
			if (text)
				edit.formatted = {
					...(cell.richText && { richText: cell.richText }),
					...(cell.phonetic && { phonetic: cell.phonetic }),
				};
			edits.push(edit);
		}
	}
	if (mode === 'existing') return;
	for (const [row, cells] of rows) {
		const original = previous.get(row);
		for (const [col, cell] of cells) {
			if (original?.has(col)) continue;
			if (mode === 'xlsb' && cell.styleId !== undefined) {
				if (!plain({ ...cell, styleId: 0 })) refuse();
				edits.push({ tab, row, col, value: cell.value, added: true, styleId: cell.styleId });
				continue;
			}
			// A new unformatted record must not mask a row/column style override.
			if (
				cell.value === null ||
				!plain(cell) ||
				before.rowInfo.get(row)?.styleId ||
				before.columns.some((c) => c.styleId && col >= c.min && col <= c.max)
			)
				refuse();
			edits.push({ tab, row, col, value: cell.value, added: true });
		}
	}
}

export function binaryChanges(base: Workbook, book: Workbook, createCells = false): BinaryChange[] {
	const current = metadata(book);
	// An edit can append styles. Changing the meaning of an existing style
	// would also affect unedited binary cells, including those we cannot read.
	if (base.format === 'xlsb') current.styles = current.styles.slice(0, base.styles.length);
	if (!deepEqual(metadata(base), current) || base.sheets.length !== book.sheets.length) refuse();
	const edits: BinaryChange[] = [];
	const mode = base.format === 'xlsb' ? 'xlsb' : createCells ? 'xls' : 'existing';
	for (const [index, sheet] of base.sheets.entries())
		planSheet(index, sheet, book.sheets[index]!, edits, mode);
	return edits;
}
