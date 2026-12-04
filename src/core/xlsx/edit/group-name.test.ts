import { expect, it } from 'vitest';
import { createWorkbook } from '../workbook';
import { nextGroupName } from './group-drawings';

it('numbers a new group past the base name suffix in linear time', () => {
	const sheet = createWorkbook({ sheets: ['A'] }).sheets[0]!;
	expect(nextGroupName(sheet, 'Group 8')).toBe('Group 1');
	expect(nextGroupName(sheet, 'Group')).toBe('Group 1');
	expect(nextGroupName(sheet, 'Group8')).toBe('Group8 1');
	const started = performance.now();
	nextGroupName(sheet, `G${'\t'.repeat(100_000)}x`);
	expect(performance.now() - started).toBeLessThan(1000);
});
