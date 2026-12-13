import { expect, it } from 'vitest';
import { docPropertyResult } from './doc-property-field';
import { formatMergeNumber } from './mail-merge/number-picture';

const properties = {
	core: { title: 'Plan' },
	app: { docSecurity: 2 },
	custom: [
		{ name: 'Budget', type: 'r8', value: 1234.5 },
		{ name: 'Count', type: 'i4', value: 7 },
		{ name: 'Client', type: 'lpwstr', value: 'Acme' },
	],
} as Parameters<typeof docPropertyResult>[1];

it('formats a numeric property with its \\# picture', () => {
	expect(
		docPropertyResult(
			'DOCPROPERTY Budget \\# "#,##0.00"',
			properties,
			undefined,
			formatMergeNumber,
		),
	).toBe('1,234.50');
	expect(
		docPropertyResult('DOCPROPERTY Count \\# "000"', properties, undefined, formatMergeNumber),
	).toBe('007');
	expect(
		docPropertyResult('DOCPROPERTY Security \\# "0.0"', properties, undefined, formatMergeNumber),
	).toBe('2.0');
});

it('keeps the saved result when it cannot apply the picture', () => {
	// Without a formatter the picture is not evaluated.
	expect(docPropertyResult('DOCPROPERTY Budget \\# "0"', properties)).toBeUndefined();
	// A text or date value under a number picture.
	expect(
		docPropertyResult('DOCPROPERTY Client \\# "0"', properties, undefined, formatMergeNumber),
	).toBeUndefined();
	expect(
		docPropertyResult('DOCPROPERTY Title \\# "0"', properties, undefined, formatMergeNumber),
	).toBeUndefined();
	// A property without a picture is unchanged.
	expect(docPropertyResult('DOCPROPERTY Budget', properties, undefined, formatMergeNumber)).toBe(
		'1234.5',
	);
});
