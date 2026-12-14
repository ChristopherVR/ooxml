/** PowerPoint's single-spaced line pitch, in ems of the line's largest font. */
export const LINE_PITCH_EM = 1.2;

/** Where the baseline sits inside a line's pitch (fraction from its top). */
const BASELINE_FRACTION = 0.805;

/** Ink height estimate (ems above the baseline) with no outline or DOM metrics. */
export const FALLBACK_CAP_HEIGHT_EM = 0.72;

/** The editor and static SVG use the same PowerPoint line pitch and alignment.
 * A short line keeps its own width inside the widest line's envelope. */
export function positionEnvelopeRows<T extends { width: number; fontSize: number }>(
	rows: readonly T[],
	align: string | undefined,
) {
	const width = rows.reduce((max, row) => Math.max(max, row.width), 0);
	let baseline = 0;
	let previousSize: number | undefined;
	return rows.map((row) => {
		const size = row.fontSize;
		if (previousSize !== undefined)
			baseline +=
				LINE_PITCH_EM * ((1 - BASELINE_FRACTION) * previousSize + BASELINE_FRACTION * size);
		previousSize = size;
		const slack = width - row.width;
		const x = align === 'right' ? slack : align === 'center' || align === undefined ? slack / 2 : 0;
		return { row, x, baseline };
	});
}
