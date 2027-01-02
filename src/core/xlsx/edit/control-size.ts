// A form control set to move but not size with cells keeps its size when rows or columns in it are
// inserted, deleted, resized or hidden; one set to do neither keeps its place too. Its anchor names
// two cells either way, so it is fitted to the grid again after each edit that changes the grid,
// and after undoing or redoing one. All of it is about the sheet as it is in Default: the rows that
// a sheet view of the user hides are not hidden for anybody else, nor in the saved file.
import { EMU_PER_PIXEL } from '../../units/constants';
import { isHiddenInDefault } from '../filter-row-state';
import { anchorToPixelBox, pixelBoxToAnchor, type PixelBox } from '../layout/anchors';
import { createGridMetrics, type GridMetrics } from '../layout/metrics';
import type { DrawingAnchor, FormControlObject, RowInfo, Workbook, Worksheet } from '../model';
import type { EditScope, SheetPart } from './history';

const GRID_PARTS: ReadonlySet<SheetPart> = new Set<SheetPart>([
	'columns',
	'rowInfo',
	'defaultColWidth',
	'defaultRowHeight',
]);

export const isGridPart = (part: SheetPart): boolean => GRID_PARTS.has(part);

/** Whether an edit of `scope` can change where the rows and columns of a sheet are. */
export const changesGrid = (scope: EditScope, sheet: number): boolean =>
	scope.kind === 'workbook' ||
	((scope.kind === 'shift' || scope.kind === 'sheet' || scope.kind === 'rowInfo') &&
		scope.sheet === sheet) ||
	(scope.kind === 'parts' && scope.sheet === sheet && scope.parts.some(isGridPart));

const isSame = (a: PixelBox, b: PixelBox): boolean =>
	(['x', 'y', 'w', 'h'] as const).every((key) => Math.abs(a[key] - b[key]) < 0.01);

/** Whether the anchor ends in the cell it names: another reader may stop at the edge of the cell. */
const endsInCell = ({ to }: DrawingAnchor, grid: GridMetrics): boolean =>
	!to ||
	(to.colOffset <= grid.colWidth(to.col) * EMU_PER_PIXEL &&
		to.rowOffset <= grid.rowHeight(to.row) * EMU_PER_PIXEL);

/** The grid in Default. The cells only tell how far it scrolls, so they are not looked at. */
function defaultGrid(sheet: Worksheet): GridMetrics {
	let { rowInfo } = sheet;
	if (sheet.activeNamedView) {
		rowInfo = new Map<number, RowInfo>();
		for (const [row, info] of sheet.rowInfo)
			rowInfo.set(row, { ...info, hidden: isHiddenInDefault(info) });
	}
	return createGridMetrics({ ...sheet, rowInfo, rows: new Map() }, { zoom: 100 });
}

/**
 * Notes where such controls are on the sheets whose grid is about to change. What it returns puts
 * them right afterwards; undefined when there are none.
 */
export function keepControlSizes(
	workbook: Workbook,
	isChanged: (sheet: number) => boolean,
): (() => void) | undefined {
	const settlers = workbook.sheets.flatMap((sheet, s) => {
		if (!isChanged(s)) return [];
		const controls = sheet.drawings.filter(
			(drawing): drawing is FormControlObject =>
				drawing.kind === 'formControl' && !!drawing.editAs && !!drawing.anchor.to,
		);
		if (!controls.length) return [];
		const before = defaultGrid(sheet);
		const boxes = controls.map(({ anchor }) => anchorToPixelBox(sheet, anchor, before, 0));
		const wereInCell = controls.map(({ anchor }) => endsInCell(anchor, before));
		return [
			(): void => {
				const grid = defaultGrid(sheet);
				for (const [n, control] of controls.entries()) {
					const box = boxes[n]!;
					// In hidden rows or columns only: its size is not known.
					if (!box.w || !box.h) continue;
					const now = anchorToPixelBox(sheet, control.anchor, grid, 0);
					const stays = control.editAs === 'absolute';
					const want = stays ? box : { ...now, w: box.w, h: box.h };
					if (isSame(now, want) && (endsInCell(control.anchor, grid) || !wereInCell[n])) continue;
					const anchor = pixelBoxToAnchor(sheet, want, grid, 'twoCell');
					control.anchor = stays ? anchor : { ...anchor, from: control.anchor.from };
					control.moved = true;
					delete control.legacyAnchor;
				}
			},
		];
	});
	return settlers.length ? () => settlers.forEach((settle) => settle()) : undefined;
}
