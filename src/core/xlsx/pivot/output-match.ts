// Whether the cells of a PivotTable are what its definition gives. Everything that edits a report
// writes both, so they only differ after two people changed one report at the same moment in a room.
import { getCell } from '../cells';
import type { PivotTable, Worksheet } from '../model';
import { pivotGrid } from './aggregate';

/** Two sums of the same numbers can differ in the last digit: Excel adds them in another order. */
export const sameOutput = (a: unknown, b: unknown): boolean =>
	typeof a === 'number' && typeof b === 'number'
		? Math.abs(a - b) <= 1e-14 * Math.max(Math.abs(a), Math.abs(b))
		: JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

/** Whether laying the report out twice can give two results (a calculated field with `RAND()`). */
export const isVolatilePivot = (pivot: PivotTable): boolean =>
	[...(pivot.formulaFields ?? []), ...(pivot.calculatedItems ?? [])].some(({ formula }) =>
		/(?:RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i.test(formula),
	);

/** Compares every cell of the report with a layout made from its cached records. */
export function pivotOutputMatches(sheet: Worksheet, pivot: PivotTable): boolean {
	if (isVolatilePivot(pivot)) return true;
	let values: ReturnType<typeof pivotGrid>['values'];
	try {
		({ values } = pivotGrid(pivot));
	} catch {
		return false;
	}
	const { start } = pivot.location;
	return values.every((line, r) =>
		line.every((value, c) => {
			const cell = getCell(sheet, start.row + r, start.col + c);
			return cell?.formula === undefined && sameOutput(cell?.value, value);
		}),
	);
}
