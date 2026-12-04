// The height Excel gives one line of text in an automatic row, by font size and family.
import {
	ROW_PIXELS,
	ROW_PIXELS_FIRST_EM,
	ROW_PIXELS_STEP_OFFSET,
} from './row-line-heights.generated';

/** Excel's row heights (points) for Calibri at common font sizes (points). */
const LINE_HEIGHTS: readonly [number, number][] = [
	[6, 8.25],
	[8, 11.25],
	[9, 12],
	[10, 12.75],
	[11, 15],
	[12, 15.75],
	[14, 18.75],
	[16, 21],
	[18, 23.25],
	[20, 26.25],
	[22, 28.5],
	[24, 31.5],
	[26, 33.75],
	[28, 36.75],
	[36, 46.5],
	[48, 63],
	[72, 93.75],
];

/** Points per pixel at 96 dpi, the step between row heights. */
const PIXEL_POINTS = 0.75;

function calibriLinePoints(sizePt: number): number {
	const first = LINE_HEIGHTS[0] as [number, number];
	const last = LINE_HEIGHTS[LINE_HEIGHTS.length - 1] as [number, number];
	if (sizePt <= first[0]) return (first[1] / first[0]) * sizePt;
	if (sizePt >= last[0]) return (last[1] / last[0]) * sizePt;
	let i = 1;
	while ((LINE_HEIGHTS[i] as [number, number])[0] < sizePt) i++;
	const [s0, h0] = LINE_HEIGHTS[i - 1] as [number, number];
	const [s1, h1] = LINE_HEIGHTS[i] as [number, number];
	return h0 + ((h1 - h0) * (sizePt - s0)) / (s1 - s0);
}

/** Rows in pixels by pixel em of the measured families, read from the table on first use. */
let familyRows: Map<string, readonly number[]> | undefined;

function familyRowPixels(family: string): readonly number[] | undefined {
	if (!familyRows) {
		familyRows = new Map();
		for (const line of ROW_PIXELS.split('\n')) {
			const [name, first, steps] = line.split('|');
			if (!name || !first || !steps) continue;
			const pixels = [+first];
			// `a` is a step of -ROW_PIXELS_STEP_OFFSET pixels, `b` one more, and so on.
			for (let i = 0, at = +first; i < steps.length; i++) {
				at += steps.charCodeAt(i) - 97 - ROW_PIXELS_STEP_OFFSET;
				pixels.push(at);
			}
			familyRows.set(name, pixels);
		}
	}
	return familyRows.get(family.trim().toLowerCase());
}

/**
 * Points one line of text in a font of `sizePt` needs in an automatic row, in whole pixels at
 * 96 dpi. Excel sizes the row to the font family as well as the size: families with measured rows
 * (`row-line-heights.generated`) are read at the font's whole pixel em; Calibri, the families
 * whose rows match it and families that were not measured follow Calibri's table. Rows for the
 * regular face serve bold and italic too, which Excel rows the same or a pixel apart.
 */
export function lineHeightPoints(sizePt: number, family?: string): number {
	const rows = family ? familyRowPixels(family) : undefined;
	let pixels: number;
	if (rows) {
		const em = (sizePt * 96) / 72;
		const index = Math.round(em) - ROW_PIXELS_FIRST_EM;
		const last = rows.length - 1;
		if (index < 0) pixels = ((rows[0] as number) * em) / ROW_PIXELS_FIRST_EM;
		else if (index > last) pixels = ((rows[last] as number) * em) / (ROW_PIXELS_FIRST_EM + last);
		else pixels = rows[index] as number;
	} else pixels = calibriLinePoints(sizePt) / PIXEL_POINTS;
	// Row heights are whole pixels (0.75 pt at 96 dpi).
	return Math.max(PIXEL_POINTS, Math.ceil(pixels - 1e-9) * PIXEL_POINTS);
}
