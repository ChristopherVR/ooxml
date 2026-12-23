// Which of the editor's edits may leave their recalculation paused, so typing goes on while a slow
// workbook calculates (`EditSession.calculation`). Everything not named here gets final values:
// the paused calculation is finished before it runs, and its own recalculation runs to the end.
import type { CellRange } from '../address';
import type { EditSession } from '../edit/types';

/** Commands that read no formula result: they run at once and join a paused calculation. */
const JOINS: ReadonlySet<string> = new Set([
	'cells.delete',
	'cells.delete-columns',
	'cells.delete-rows',
	'cells.delete-split',
	'cells.insert',
	'cells.insert-columns',
	'cells.insert-rows',
	'cells.insert-split',
	'edit.delete',
	'edit.redo',
	'edit.select-all',
	'edit.select-column',
	'edit.select-row',
	'edit.undo',
	'formulas.calculate-now',
	'formulas.calculate-sheet',
	'home.bold',
	'home.borders',
	'home.clear-all',
	'home.clear-contents',
	'home.clear-formats',
	'home.fill-color',
	'home.font-color',
	'home.font-name',
	'home.font-size',
	'home.italic',
	'home.number-format',
	'home.percent',
	'home.underline',
	'sheet.next',
	'sheet.previous',
	'sheet.rename',
	'view.formula-bar',
	'view.set-zoom',
	'view.zoom',
]);

/** Commands that read results first, whose own recalculation may still pause. */
const STARTS: ReadonlySet<string> = new Set([
	'edit.fill-down',
	'edit.fill-right',
	'edit.paste',
	'edit.paste-values',
	'home.autosum',
	'home.fill-down',
	'home.fill-left',
	'home.fill-right',
	'home.fill-up',
	'home.paste',
	'home.paste-formatting',
	'home.paste-formulas',
	'home.paste-transpose',
	'home.paste-values',
]);

/** Runs an edit whose recalculation may pause, in a session that calculates in slices. */
export function interactively<T>(session: EditSession | undefined, edit: () => T): T {
	const calculation = session?.calculation;
	return calculation ? calculation.interactively(edit) : edit();
}

/** Runs the command `id`: its recalculation pauses, or a paused one ends first, as it allows. */
export function runCommand<T>(session: EditSession | undefined, id: string, run: () => T): T {
	const calculation = session?.calculation;
	if (!calculation) return run();
	const joins = JOINS.has(id);
	if (!joins) calculation.finish();
	return joins || STARTS.has(id) ? calculation.interactively(run) : run();
}

/** Clears `ranges` in one undo step; one range joins a paused calculation, a batch ends it. */
export function clearRanges(
	session: EditSession,
	sheet: number,
	ranges: readonly CellRange[],
	what: Parameters<EditSession['clearRange']>[2],
	label: string,
): void {
	const [range] = ranges;
	if (range && ranges.length === 1 && session.calculation?.progress())
		session.clearRange(sheet, range, what);
	else
		session.batch(label, () => {
			for (const each of ranges) session.clearRange(sheet, each, what);
		});
}
