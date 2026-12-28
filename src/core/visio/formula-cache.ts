/** The longest formula that is parsed, in characters. */
export const MAX_FORMULA = 8192;
/**
 * What the cache of parsed formulas (`parseVisioFormula`) keeps: so many formulas, of so many
 * characters in all. It starts again when it is full, so a file of long formulas that are all
 * different cannot fill the heap through it.
 */
export const formulaCacheFull = (formulas: number, characters: number): boolean =>
	formulas >= 4096 || characters > 500_000;
