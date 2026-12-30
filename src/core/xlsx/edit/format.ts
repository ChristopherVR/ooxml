import { type CellRange, normalizeRange } from '../address';
import { forEachCellInRange } from '../cells';
import type { Cell, RichTextRun, Workbook, Worksheet } from '../model';
import { type StylePatch, applyStylePatch, styleAt } from '../styles';
import { editColumns } from './columns';
import { addColumnIntersections, addRowIntersections, rowBaseStyle } from './format-lines';
import {
	type EditContext,
	ensureCell,
	forEachPosition,
	isWholeColumns,
	isWholeRows,
	pruneCell,
	sheetAt,
} from './context';
import type { EditScope } from './history';
import { patchRunFonts } from './run-fonts';

/** A memoised `applyStylePatch`, so a large range interns each distinct result once. */
export function stylePatcher(
	workbook: Workbook,
	patch: StylePatch,
): (id: number | undefined) => number {
	const memo = new Map<number, number>();
	return (id) => {
		const key = id ?? 0;
		let next = memo.get(key);
		if (next === undefined) {
			next = applyStylePatch(workbook, id, patch);
			memo.set(key, next);
		}
		return next;
	};
}

/** Applies a patch to every cell of a range in place (no undo step). */
export function patchRange(
	workbook: Workbook,
	sheet: Worksheet,
	range: CellRange,
	patch: StylePatch,
): void {
	patchRangeWith(sheet, range, stylePatcher(workbook, patch));
}

export function patchRangeWith(
	sheet: Worksheet,
	range: CellRange,
	patcher: (id: number | undefined) => number,
	patchRuns?: (runs: RichTextRun[]) => RichTextRun[],
): void {
	const r = normalizeRange(range);
	const setId = (target: { styleId?: number }, id: number): void => {
		if (id) target.styleId = id;
		else delete target.styleId;
	};
	const patchCell = (cell: Cell): void => {
		setId(cell, patcher(cell.styleId));
		if (patchRuns && cell.richText) cell.richText = patchRuns(cell.richText);
	};
	if (isWholeColumns(r) || isWholeRows(r)) {
		const wholeSheet = isWholeColumns(r) && isWholeRows(r);
		if (!wholeSheet && isWholeColumns(r)) addColumnIntersections(sheet, r, patcher);
		if (!wholeSheet && isWholeRows(r)) addRowIntersections(sheet, r, patcher);
		if (isWholeColumns(r)) {
			const cols: number[] = [];
			for (let c = r.start.col; c <= r.end.col; c++) cols.push(c);
			editColumns(sheet, cols, (info) => setId(info, patcher(info.styleId)));
		}
		if (wholeSheet) {
			// Rows with their own style override the columns, so they take the patch too.
			for (const info of sheet.rowInfo.values())
				if (info.styleId !== undefined) setId(info, patcher(info.styleId));
		} else if (isWholeRows(r))
			for (let row = r.start.row; row <= r.end.row; row++) {
				const info = sheet.rowInfo.get(row) ?? {};
				setId(info, patcher(info.styleId ?? rowBaseStyle(sheet, row)));
				sheet.rowInfo.set(row, info);
			}
		const stored: [number, number][] = [];
		forEachCellInRange(sheet, r, (cell, row, col) => {
			patchCell(cell);
			stored.push([row, col]);
		});
		for (const [row, col] of stored) pruneCell(sheet, row, col);
		return;
	}
	forEachPosition(sheet, r, (row, col) => {
		patchCell(ensureCell(sheet, row, col));
		pruneCell(sheet, row, col);
	});
}

/** What a format edit can change: the cells of its ranges, plus row and column styles. */
export function formatScopes(index: number, ranges: CellRange[]): EditScope[] {
	const cells: EditScope = { kind: 'cells', sheet: index, ranges };
	const whole = ranges.some((r) => isWholeColumns(r) || isWholeRows(r));
	return whole ? [cells, { kind: 'parts', sheet: index, parts: ['columns', 'rowInfo'] }] : [cells];
}

export function applyStyle(
	ctx: EditContext,
	s: number,
	ranges: CellRange[],
	patch: StylePatch,
	options?: { includeRuns?: boolean },
): void {
	const sheet = sheetAt(ctx.workbook, s);
	const normalized = ranges.map(normalizeRange);
	if (!normalized.length) return;
	const patcher = stylePatcher(ctx.workbook, patch);
	const font = options?.includeRuns && patch.font;
	const patchRuns = font
		? (runs: RichTextRun[]) => patchRunFonts(runs, font, styleAt(ctx.workbook, 0).font.size)
		: undefined;
	ctx.run(
		'Format cells',
		'format',
		formatScopes(s, normalized),
		() => {
			for (const range of normalized) patchRangeWith(sheet, range, patcher, patchRuns);
		},
		{ sheet: s, ranges: normalized },
	);
}
