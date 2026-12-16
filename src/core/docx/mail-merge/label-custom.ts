// Custom label sheets, as Word's New Label (Label Details) dialog describes them: the top and side
// margins, the vertical and horizontal pitch (a label plus the gap after it), the label size, the
// number across and down, and the page size. Everything is in twips.
import { twips } from '../../units/units';
import type { LabelSpec } from './label-catalogue';

/** The vendor custom labels are listed under. */
export const CUSTOM_LABEL_VENDOR = 'Custom';

export interface LabelDimensions {
	name: string;
	topMargin: number;
	sideMargin: number;
	verticalPitch: number;
	horizontalPitch: number;
	height: number;
	width: number;
	across: number;
	down: number;
	pageWidth: number;
	pageHeight: number;
}

/** Page sizes the dialog offers, `[id, width, height]` in twips; anything else is a custom size. */
export const labelPageSizes: ReadonlyArray<readonly [id: string, width: number, height: number]> = [
	['letter', 12_240, 15_840],
	['legal', 12_240, 20_160],
	['a4', 11_906, 16_838],
	['a5', 8_391, 11_906],
];

/** The engine's sheet limits (`createLabels`) and Word's largest page, 22 inches. */
export const LABEL_LIMITS = { across: 15, down: 50, page: 31_680, name: 64 } as const;

export type LabelDimensionIssue =
	| 'name'
	| 'number'
	| 'across'
	| 'down'
	| 'size'
	| 'pitch'
	| 'page'
	| 'fit';

/**
 * Why Word would refuse these dimensions, or `null`. The checks follow its dialog: a name, whole
 * numbers across and down, positive sizes, a pitch at least the label it carries, and a sheet that
 * holds the margin plus every label on the page.
 */
export function labelDimensionIssue(d: LabelDimensions): LabelDimensionIssue | null {
	const name = d.name.trim();
	if (!name || name.length > LABEL_LIMITS.name) return 'name';
	const values = [
		d.topMargin,
		d.sideMargin,
		d.verticalPitch,
		d.horizontalPitch,
		d.height,
		d.width,
		d.pageWidth,
		d.pageHeight,
	];
	if (values.some((value) => !Number.isFinite(value) || value < 0)) return 'number';
	if (!Number.isInteger(d.across) || d.across < 1 || d.across > LABEL_LIMITS.across)
		return 'across';
	if (!Number.isInteger(d.down) || d.down < 1 || d.down > LABEL_LIMITS.down) return 'down';
	if (d.width <= 0 || d.height <= 0) return 'size';
	if (
		d.pageWidth <= 0 ||
		d.pageHeight <= 0 ||
		d.pageWidth > LABEL_LIMITS.page ||
		d.pageHeight > LABEL_LIMITS.page
	)
		return 'page';
	if ((d.across > 1 && d.horizontalPitch < d.width) || (d.down > 1 && d.verticalPitch < d.height))
		return 'pitch';
	// A twip of slack absorbs the rounding of a measurement typed in inches or centimetres.
	const across = d.sideMargin + (d.across - 1) * d.horizontalPitch + d.width;
	const down = d.topMargin + (d.down - 1) * d.verticalPitch + d.height;
	if (across > d.pageWidth + 1 || down > d.pageHeight + 1) return 'fit';
	return null;
}

const whole = (value: number) => twips(Math.max(0, Math.round(value)));

/** The sheet a valid set of dimensions describes, listed under `CUSTOM_LABEL_VENDOR`. */
export function customLabelSpec(d: LabelDimensions): LabelSpec {
	const issue = labelDimensionIssue(d);
	if (issue) throw new RangeError(`Invalid label dimensions (${issue}).`);
	return {
		vendor: CUSTOM_LABEL_VENDOR,
		product: d.name.trim(),
		description: '',
		columns: d.across,
		rows: d.down,
		pageWidth: whole(d.pageWidth),
		pageHeight: whole(d.pageHeight),
		left: whole(d.sideMargin),
		top: whole(d.topMargin),
		width: whole(d.width),
		height: whole(d.height),
		gap: whole(d.across > 1 ? d.horizontalPitch - d.width : 0),
		verticalGap: whole(d.down > 1 ? d.verticalPitch - d.height : 0),
	};
}

/** The dimensions of a sheet, for the Details view or as the start of a new label. */
export function labelDimensions(spec: LabelSpec, name = spec.product): LabelDimensions {
	return {
		name,
		topMargin: spec.top,
		sideMargin: spec.left,
		verticalPitch: spec.height + spec.verticalGap,
		horizontalPitch: spec.width + spec.gap,
		height: spec.height,
		width: spec.width,
		across: spec.columns,
		down: spec.rows,
		pageWidth: spec.pageWidth,
		pageHeight: spec.pageHeight,
	};
}

/** Custom labels read back from storage: malformed or invalid entries and repeated names drop. */
export function parseCustomLabels(value: unknown): LabelSpec[] {
	if (!Array.isArray(value)) return [];
	const labels: LabelSpec[] = [];
	const names = new Set<string>();
	for (const entry of value.slice(0, 200)) {
		if (!entry || typeof entry !== 'object') continue;
		const raw = entry as Record<string, unknown>;
		const number = (key: string) => (typeof raw[key] === 'number' ? (raw[key] as number) : NaN);
		const name = typeof raw.product === 'string' ? raw.product : '';
		const dimensions: LabelDimensions = {
			name,
			topMargin: number('top'),
			sideMargin: number('left'),
			verticalPitch: number('height') + number('verticalGap'),
			horizontalPitch: number('width') + number('gap'),
			height: number('height'),
			width: number('width'),
			across: number('columns'),
			down: number('rows'),
			pageWidth: number('pageWidth'),
			pageHeight: number('pageHeight'),
		};
		const key = name.trim().toLocaleLowerCase('en');
		if (labelDimensionIssue(dimensions) || names.has(key)) continue;
		names.add(key);
		labels.push(customLabelSpec(dimensions));
	}
	return labels;
}
