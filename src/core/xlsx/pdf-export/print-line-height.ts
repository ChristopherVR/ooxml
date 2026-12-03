// Excel's print-device line heights, measured from its native PDF export (issue #710).

/**
 * Points one line of a regular 11 pt font takes in Excel's printed rows. Excel recomputes
 * automatic rows for the printer, so a row of n lines prints n times this value (Calibri:
 * 14.52, 29.04, 43.56, 58.08 pt for 1 to 4 lines), and lines inside a wrapped cell are this far
 * apart. Only measured fonts are listed; others keep the screen line heights.
 */
const PRINT_LINE_POINTS = new Map([
	['calibri', 14.52],
	['aptos narrow', 15.24],
]);

/** Excel's printed line height (points) for a font, when it is known. */
export function printLinePoints(
	family: string,
	sizePt: number,
	bold: boolean,
	italic: boolean,
): number | undefined {
	if (bold || italic || Math.abs(sizePt - 11) > 1e-6) return undefined;
	return PRINT_LINE_POINTS.get(family.trim().toLowerCase());
}
