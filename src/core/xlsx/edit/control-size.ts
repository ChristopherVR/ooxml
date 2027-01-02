// A form control set to move but not size with cells keeps its size when rows or columns in it are
// inserted, deleted, resized or hidden; one set to do neither keeps its place too. Its anchor names
// two cells either way, so it is fitted to the grid again after each edit that changes the grid.
import { anchorToPixelBox, pixelBoxToAnchor, type PixelBox } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import type { FormControlObject, Workbook } from '../model';
import type { EditScope, SheetPart } from './history';

const GRID_PARTS: ReadonlySet<SheetPart> = new Set<SheetPart>([
	'columns',
	'rowInfo',
	'defaultColWidth',
	'defaultRowHeight',
]);

const changesGrid = (scope: EditScope, sheet: number): boolean =>
	scope.kind === 'workbook' ||
	((scope.kind === 'shift' || scope.kind === 'sheet' || scope.kind === 'rowInfo') &&
		scope.sheet === sheet) ||
	(scope.kind === 'parts' &&
		scope.sheet === sheet &&
		scope.parts.some((part) => GRID_PARTS.has(part)));

const recordsDrawings = (scope: EditScope, sheet: number): boolean =>
	scope.kind === 'workbook' ||
	scope.kind === 'refs' ||
	scope.kind === 'shift' ||
	(scope.kind === 'sheet' && scope.sheet === sheet) ||
	(scope.kind === 'parts' && scope.sheet === sheet && scope.parts.includes('drawings'));

const isSame = (a: PixelBox, b: PixelBox): boolean =>
	(['x', 'y', 'w', 'h'] as const).every((key) => Math.abs(a[key] - b[key]) < 0.01);

/**
 * Notes where such controls are before an edit of `scopes`. Undefined when there are none; else
 * what the edit must record besides, and what puts them right once it is made. A sheet shown in
 * a view of its user's own is left alone: the rows that hides are not hidden for anybody else.
 */
export function keepControlSizes(
	workbook: Workbook,
	scopes: readonly EditScope[],
): { record: EditScope[]; settle: () => void } | undefined {
	const record: EditScope[] = [];
	const settlers = workbook.sheets.flatMap((sheet, s) => {
		if (sheet.activeNamedView || !scopes.some((scope) => changesGrid(scope, s))) return [];
		const controls = sheet.drawings.filter(
			(drawing): drawing is FormControlObject =>
				drawing.kind === 'formControl' && !!drawing.editAs && !!drawing.anchor.to,
		);
		if (!controls.length) return [];
		if (!scopes.some((scope) => recordsDrawings(scope, s)))
			record.push({ kind: 'parts', sheet: s, parts: ['drawings'] });
		const before = createGridMetrics(sheet, { zoom: 100 });
		const boxes = controls.map(({ anchor }) => anchorToPixelBox(sheet, anchor, before, 0));
		const settle = (): void => {
			const grid = createGridMetrics(sheet, { zoom: 100 });
			for (const [n, control] of controls.entries()) {
				const box = boxes[n]!;
				const now = anchorToPixelBox(sheet, control.anchor, grid, 0);
				const stays = control.editAs === 'absolute';
				const want = stays ? box : { ...now, w: box.w, h: box.h };
				if (isSame(now, want)) continue;
				const anchor = pixelBoxToAnchor(sheet, want, grid, 'twoCell');
				control.anchor = stays ? anchor : { ...anchor, from: control.anchor.from };
				control.moved = true;
				delete control.legacyAnchor;
			}
		};
		return [settle];
	});
	return settlers.length
		? {
				record,
				settle: () => {
					for (const settle of settlers) settle();
				},
			}
		: undefined;
}
