/** Saved ShapeSheet errors (MS-VSDX Cell_Type, attribute E) and their evaluator codes. */
export const savedCellErrors: ReadonlyMap<string, string> = new Map([
	['#DIM!', 'saved-cell-error'],
	['#DIV/0!', 'saved-cell-error'],
	['#VALUE!', 'saved-value-error'],
	['#REF!', 'saved-cell-error'],
	['#NUM!', 'saved-cell-error'],
	['#N/A', 'na'],
]);
