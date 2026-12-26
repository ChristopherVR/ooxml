import { describe, expect, it } from 'vitest';
import { formatRange, normalizeRange } from './address';
import { fixedTarget } from './named-range';

describe('fixedTarget', () => {
	it.each([
		['Sheet1!$A$1', 'Sheet1', undefined, 'A1'],
		["='My Sheet'!$B$2:$C$4", 'My Sheet', undefined, 'B2:C4'],
		["'It''s'!$A$1", "It's", undefined, 'A1'],
		['[2]Data!$A$1', 'Data', '2', 'A1'],
		["'[Other.xlsx]Data'!$A$1", 'Data', 'Other.xlsx', 'A1'],
		[' =Sheet1!$C$4:$B$2 ', 'Sheet1', undefined, 'B2:C4'],
	])('reads %s', (formula, sheet, book, area) => {
		const target = fixedTarget(formula)!;
		expect([target.prefix.sheet, target.prefix.book]).toEqual([sheet, book]);
		expect(formatRange(normalizeRange(target.ref))).toBe(area);
	});

	it('reads whole columns and rows, which are fixed in one direction only', () => {
		expect(fixedTarget('Sheet1!$A:$B')?.ref.kind).toBe('cols');
		expect(fixedTarget('Sheet1!$1:$2')?.ref.kind).toBe('rows');
	});

	it.each([
		'$A$1',
		'Sheet1!A1',
		'Sheet1!$A1:$B$2',
		'Sheet1:Sheet3!$A$1',
		'[1]!Rate',
		'Sheet1!Rate',
		'Sheet1!$A$1#',
		'Sheet1!$A$1+1',
		'Sheet1!$A$1.Name',
		'Sheet1! $A$1',
		'= Sheet1!$A$1',
		'==Sheet1!$A$1',
		'Sheet1!#REF!',
		"'Sheet1!$A$1",
		'.5!$A$1',
		'Sheet1!$A$1,Sheet1!$B$2',
		'OFFSET(Sheet1!$A$1,1,1)',
		'"Sheet1!$A$1"',
		'',
	])('refuses %s', (formula) => {
		expect(fixedTarget(formula)).toBeUndefined();
	});
});
