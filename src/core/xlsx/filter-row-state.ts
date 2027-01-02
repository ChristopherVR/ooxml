// How a row notes what a filter does with it, apart from the code that evaluates filters.
import type { RowInfo, Worksheet } from './model';

const isHiddenByHand = (info: RowInfo): boolean =>
	!!(info.manuallyHidden || (info.hidden && !info.filteredOut));

/** Whether a row of a sheet that shows a sheet view is hidden in Default. */
export const isHiddenInDefault = (info: RowInfo): boolean =>
	!!info.defaultFilteredOut || isHiddenByHand(info);

/** Records a filter result while preserving manual hiding and other row metadata. */
export function setRowFiltered(
	sheet: Worksheet,
	row: number,
	filteredOut: boolean,
	hasCriteria = false,
): void {
	const info = { ...sheet.rowInfo.get(row) };
	const manual = isHiddenByHand(info);
	if (filteredOut) {
		info.hidden = true;
		info.filteredOut = true;
		if (manual) info.manuallyHidden = true;
	} else {
		delete info.filteredOut;
		delete info.manuallyHidden;
		if (manual) {
			info.hidden = true;
			if (hasCriteria) info.filteredOut = false;
		} else delete info.hidden;
	}
	if (Object.keys(info).length) sheet.rowInfo.set(row, info);
	else sheet.rowInfo.delete(row);
}
