// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Percentage widths of tables, cells and the grid columns a row leaves empty
// (`ST_MeasurementOrPercent`): what one may be, and how it is written.

/** Fiftieths of a percent in 32 bits: far past any page, and sums of such widths stay finite. */
const MAX_FIFTIETHS = 2 ** 31 - 1;

/** A width as a share of the text or the table (1 is 100%), no smaller than what is written. */
export const isWidthFraction = (value: unknown): value is number =>
	typeof value === 'number' && value * 5000 >= 0.5 && value * 5000 <= MAX_FIFTIETHS;

/** `fraction` when it is a width, else undefined. */
export const widthFraction = (fraction: number | undefined): number | undefined =>
	isWidthFraction(fraction) ? fraction : undefined;

/** The `w:w` of a `type="pct"` width, in fiftieths of a percent; undefined for what is no width. */
export const percentWidthValue = (fraction: number | undefined): string | undefined =>
	isWidthFraction(fraction) ? String(Math.round(fraction * 5000)) : undefined;
