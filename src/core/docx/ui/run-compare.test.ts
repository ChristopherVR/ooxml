import { describe, expect, it } from 'vitest';
import type { TextRun } from '../index';
import { sameRuns } from './run-compare';

// Insert > Blank page puts two page breaks one after the other in a paragraph. Runs that compare
// as one merged run hid the second break from the editor's incremental model.
describe('sameRuns with page and column breaks', () => {
	const text: TextRun = { text: 'Scope of the test.' };
	const page: TextRun = { text: '', break: 'page' };

	it('tells one page break from two in a row', () => {
		expect(sameRuns([text, page], [text, page, page])).toBe(false);
		expect(sameRuns([text, page, page], [text, page])).toBe(false);
	});

	it('tells two page breaks from three, and a column break from a page break', () => {
		expect(sameRuns([text, page, page], [text, page, page, page])).toBe(false);
		expect(sameRuns([text, page], [text, { text: '', break: 'column' }])).toBe(false);
	});

	it('still treats identical break runs as the same', () => {
		expect(sameRuns([text, page, page], [text, { ...page }, { ...page }])).toBe(true);
	});

	it('still merges adjacent plain text runs of one format', () => {
		expect(sameRuns([{ text: 'Scope of ' }, { text: 'the test.' }], [text])).toBe(true);
	});
});
