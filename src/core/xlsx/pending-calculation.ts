// A recalculation an editor paused leaves formulas with the values they had before the edit.
// Whoever needs the final values of a workbook (a writer, an export, a print) asks for them here,
// without knowing the edit session: the session registers how to finish while one is paused.
import { sharedWeakMap } from '../opc/shared-state';
import type { Workbook } from './model';

const paused = sharedWeakMap<Workbook, () => void>('xlsx.pausedCalculation.v1');

/** Registers (or, without `finish`, forgets) how to finish the paused calculation of `workbook`. */
export function notePausedCalculation(workbook: Workbook, finish: (() => void) | undefined): void {
	if (finish) paused.set(workbook, finish);
	else paused.delete(workbook);
}

/** Computes what a paused recalculation of `workbook` has left; nothing when none is paused. */
export function finishCalculation(workbook: Workbook): void {
	paused.get(workbook)?.();
}
