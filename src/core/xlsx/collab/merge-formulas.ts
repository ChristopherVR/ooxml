import { snapshotEqual } from '../../collab/merge-values';
import { forEachCell } from '../cells';
import { needsStoredResult } from '../formula/engine';
import type { Workbook } from '../model';

/** Recover only results Excel can calculate but our engine cannot. Never attach an older
 * formula's result to a new formula, or guess between two independent cache refreshes. */
export function restoreStoredResults(
	workbook: Workbook,
	branches: readonly Workbook[],
	issues: string[],
): void {
	const stored = needsStoredResult(workbook);
	workbook.sheets.forEach((sheet, index) => {
		const candidates = branches.map(({ sheets }) =>
			sheets.find(({ sheetId }) => sheetId === sheet.sheetId),
		);
		forEachCell(sheet, (cell, row, col) => {
			if (!cell.formula || !stored(cell.formula, index, row, col)) return;
			const [base, local, remote] = candidates.map((source) => {
				const prior = source?.rows.get(row)?.get(col);
				if (
					!prior ||
					prior.formula !== cell.formula ||
					!snapshotEqual(prior.arrayRange, cell.arrayRange)
				)
					return undefined;
				return prior.value ?? undefined;
			});
			if (
				local !== undefined &&
				remote !== undefined &&
				!snapshotEqual(local, remote) &&
				!snapshotEqual(base, local) &&
				!snapshotEqual(base, remote)
			) {
				if (!issues.length)
					issues.push('Conflicting saved results for a formula that cannot be recalculated.');
				return;
			}
			const value = snapshotEqual(local, base) ? (remote ?? local) : (local ?? remote);
			if (value !== undefined) cell.value = value;
		});
	});
}
