import { describe, expect, it } from 'vitest';
import { lineSources } from './text-box-lines';

describe('the look each line of an edited text box keeps', () => {
	it.each([
		['the first line taken out', ['Sale'], ['Summer', 'Sale'], [1]],
		['the last line taken out', ['Summer'], ['Summer', 'Sale'], [0]],
		['a line added first', ['New', 'Summer', 'Sale'], ['Summer', 'Sale'], [0, 0, 1]],
		['a line added between', ['Summer', 'New', 'Sale'], ['Summer', 'Sale'], [0, 0, 1]],
		['a line added last', ['Summer', 'Sale', 'New'], ['Summer', 'Sale'], [0, 1, 1]],
		['a line changed', ['Summer', 'Today'], ['Summer', 'Sale'], [0, 1]],
		['every line changed', ['a', 'b', 'c'], ['Summer', 'Sale'], [0, 1, 1]],
		['equal lines', ['a', 'a', 'a'], ['a', 'a'], [0, 1, 1]],
		['no line before', ['a'], [], [undefined]],
	])('%s', (_what, lines, before, expected) => {
		expect(lineSources(lines, before)).toEqual(expected);
	});
});
