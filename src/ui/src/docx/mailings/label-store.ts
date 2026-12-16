import type { LabelSpec } from 'ooxml-core/docx/mail-merge';
import { localPreference } from '../../dialog/local-preference';

/** The localStorage key of the custom labels made with New Label. */
export const CUSTOM_LABELS_KEY = 'ooxml.docx.customLabels';

// Kept raw: the stationery engine, loaded on demand, validates the entries when they are read.
const preference = localPreference<unknown>(CUSTOM_LABELS_KEY, (value) => value);

/**
 * The custom labels on this device, as Word keeps them for every document. Without browser
 * storage they last until the page closes.
 */
export function readCustomLabels(parse: (value: unknown) => LabelSpec[]): LabelSpec[] {
	return parse(preference.get());
}

export function writeCustomLabels(labels: readonly LabelSpec[]): void {
	preference.set(
		labels.map(
			({
				product,
				columns,
				rows,
				pageWidth,
				pageHeight,
				left,
				top,
				width,
				height,
				gap,
				verticalGap,
			}) => ({
				product,
				columns,
				rows,
				pageWidth,
				pageHeight,
				left,
				top,
				width,
				height,
				gap,
				verticalGap,
			}),
		),
	);
}
