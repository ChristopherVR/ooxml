import type { adoptWorkbook, canAdopt, movePlace, moveSelection } from './live-adopt';

export type { AdoptOptions, SheetShifts } from './live-adopt';

/** Shows a newer version of an open workbook in place (`./live-adopt`). */
export interface WorkbookAdopter {
	readonly canAdopt: typeof canAdopt;
	readonly adoptWorkbook: typeof adoptWorkbook;
	/** Where a cell is after rows and columns moved, and the selection of the same cells. */
	readonly movePlace: typeof movePlace;
	readonly moveSelection: typeof moveSelection;
}

/**
 * Loads what follows the stored file of an open workbook. Apart from adopting, which must run in
 * the same task as the check that nothing was edited meanwhile.
 */
export async function loadWorkbookAdopter(): Promise<WorkbookAdopter> {
	return import('./live-adopt');
}
