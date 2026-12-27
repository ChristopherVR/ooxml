import { describe, expect, it } from 'vitest';
import { lineSources } from './text-lines';
import { spreadText } from './text-spread';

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

describe('the runs of a line whose text changes', () => {
	it.each([
		['a word changed in the second run', ['Big ', 'sale'], 'Big fair', ['Big ', 'fair']],
		['text added at the end', ['Big ', 'sale'], 'Big sale now', ['Big ', 'sale now']],
		['text added at a seam', ['Big ', 'sale'], 'Big, sale', ['Big, ', 'sale']],
		['a run taken out', ['Big ', 'sale'], 'sale', ['', 'sale']],
		['everything changed', ['Big ', 'sale'], 'New', ['New', '']],
		['half of an emoji the same', ['\u{1F600}', 'a'], '\u{1F601}a', ['\u{1F601}', 'a']],
		['nothing changed', ['Big ', 'sale'], 'Big sale', ['Big ', 'sale']],
	])('%s', (_what, parts, next, expected) => {
		expect(spreadText(parts, next)).toEqual(expected);
	});
});
