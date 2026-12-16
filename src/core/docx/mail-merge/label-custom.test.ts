import { describe, expect, it } from 'vitest';
import { findLabel } from './label-catalogue';
import {
	CUSTOM_LABEL_VENDOR,
	customLabelSpec,
	labelDimensionIssue,
	labelDimensions,
	parseCustomLabels,
	type LabelDimensions,
} from './label-custom';
import { createLabels } from './labels';

const inch = 1440;
const base: LabelDimensions = {
	name: 'Shelf tags',
	topMargin: 0.5 * inch,
	sideMargin: 0.25 * inch,
	verticalPitch: 2 * inch,
	horizontalPitch: 4.125 * inch,
	height: 1.875 * inch,
	width: 4 * inch,
	across: 2,
	down: 5,
	pageWidth: 8.5 * inch,
	pageHeight: 11 * inch,
};

describe('custom labels', () => {
	it('accepts dimensions that fit the page and builds the sheet from them', () => {
		expect(labelDimensionIssue(base)).toBeNull();
		const spec = customLabelSpec(base);
		expect(spec).toMatchObject({
			vendor: CUSTOM_LABEL_VENDOR,
			product: 'Shelf tags',
			columns: 2,
			rows: 5,
			left: 360,
			top: 720,
			width: 5760,
			height: 2700,
			gap: 180,
			verticalGap: 180,
		});
		const sheet = createLabels({ product: spec.product, spec, text: 'A' });
		const table = sheet.blocks[0]!;
		expect(table.type === 'table' && table.grid).toEqual([5760, 180, 5760]);
		expect(sheet.sections?.[0]).toMatchObject({
			marginLeftTwips: 360,
			marginTopTwips: 720,
			pageWidthTwips: 12_240,
		});
	});

	it('refuses a sheet larger than the page, as Word does', () => {
		expect(labelDimensionIssue({ ...base, across: 3 })).toBe('fit');
		expect(labelDimensionIssue({ ...base, down: 6 })).toBe('fit');
		expect(labelDimensionIssue({ ...base, sideMargin: 0.5 * inch })).toBe('fit');
		// One twip of typing rounding is tolerated.
		expect(labelDimensionIssue({ ...base, sideMargin: base.sideMargin + 181 })).toBeNull();
		expect(() => customLabelSpec({ ...base, across: 3 })).toThrow(RangeError);
	});

	it('checks the name, the counts, the sizes, the pitch and the page', () => {
		expect(labelDimensionIssue({ ...base, name: '  ' })).toBe('name');
		expect(labelDimensionIssue({ ...base, width: Number.NaN })).toBe('number');
		expect(labelDimensionIssue({ ...base, topMargin: -1 })).toBe('number');
		expect(labelDimensionIssue({ ...base, across: 1.5 })).toBe('across');
		expect(labelDimensionIssue({ ...base, across: 16 })).toBe('across');
		expect(labelDimensionIssue({ ...base, down: 0 })).toBe('down');
		expect(labelDimensionIssue({ ...base, height: 0 })).toBe('size');
		expect(labelDimensionIssue({ ...base, horizontalPitch: 3 * inch })).toBe('pitch');
		expect(labelDimensionIssue({ ...base, verticalPitch: inch })).toBe('pitch');
		expect(labelDimensionIssue({ ...base, pageWidth: 23 * inch })).toBe('page');
		// With one label across, the horizontal pitch does not matter.
		expect(labelDimensionIssue({ ...base, across: 1, horizontalPitch: 0 })).toBeNull();
		expect(customLabelSpec({ ...base, across: 1, horizontalPitch: 0 }).gap).toBe(0);
	});

	it('round-trips a catalogue product through its dimensions', () => {
		const product = findLabel('5160')!;
		const dimensions = labelDimensions(product, 'Copy of 5160');
		expect(dimensions).toMatchObject({
			across: 3,
			down: 10,
			horizontalPitch: 3960,
			verticalPitch: 1440,
		});
		const {
			vendor: _vendor,
			product: _product,
			description: _description,
			aliases: _aliases,
			...sheet
		} = product;
		expect(customLabelSpec(dimensions)).toEqual({
			vendor: CUSTOM_LABEL_VENDOR,
			product: 'Copy of 5160',
			description: '',
			...sheet,
		});
	});

	it('reads stored labels back and drops malformed, invalid and repeated ones', () => {
		const spec = customLabelSpec(base);
		expect(parseCustomLabels(JSON.parse(JSON.stringify([spec])))).toEqual([spec]);
		expect(
			parseCustomLabels([
				spec,
				{ ...spec, product: 'SHELF TAGS' },
				{ ...spec, product: 'Too wide', columns: 3 },
				{ product: 'Missing' },
				null,
				'x',
			]),
		).toEqual([spec]);
		expect(parseCustomLabels({})).toEqual([]);
	});
});
