// Under a protection that closes headers and notes, only their exceptions change.
import { describe, expect, it } from 'vitest';
import type { Block, PermissionRange } from '../model';
import { hasEditableText, storyChangeAllowed } from './story-exceptions';

const everyone = (range: PermissionRange) => range.group === 'everyone';
const paragraph = (text: string, ...ranges: [from: number, to: number, id?: string][]): Block => ({
	type: 'paragraph',
	id: 'p',
	runs: [{ text }],
	...(ranges.length && {
		permissions: ranges.map(([from, to, id = '1']) => ({ id, group: 'everyone', from, to })),
	}),
});
const note = (...blocks: Block[]) => JSON.stringify({ footnotes: [{ id: '2', blocks }] });
const allowed = (before: Block[], after: Block[]) =>
	storyChangeAllowed('noteParts', note(...before), note(...after), everyone);

describe('changes to a protected story', () => {
	const before = [paragraph('LO[ed]CK', [2, 6])];
	it('allows text typed, deleted and split inside the exception', () => {
		expect(allowed(before, [paragraph('LO[ed it]CK', [2, 9])])).toBe(true);
		expect(allowed(before, [paragraph('LOCK', [2, 2])])).toBe(true);
		expect(allowed(before, [paragraph('LO[e', [2, 4]), paragraph('d]CK', [0, 2])])).toBe(true);
	});
	it.each([
		['text before it', [paragraph('XLO[ed]CK', [3, 7])]],
		['text after it', [paragraph('LO[ed]C', [2, 6])]],
		['a wider exception', [paragraph('LO[ed]CK', [1, 6])]],
		['no exception', [paragraph('LO[ed]CK')]],
		['another paragraph', [...before, paragraph('new')]],
		['a split outside it', [paragraph('L'), paragraph('O[ed]CK', [1, 5])]],
	])('refuses %s', (_name, after) => {
		expect(allowed(before, after)).toBe(false);
	});
	it('keeps the mark between two exceptions', () => {
		const two = [paragraph('ab', [0, 2, '1']), paragraph('cd', [0, 2, '2'])];
		expect(allowed(two, [paragraph('abcd', [0, 2, '1'], [2, 4, '2'])])).toBe(false);
	});
	it('never takes a note number as editable', () => {
		const numbered = (from: number): Block => ({
			type: 'paragraph',
			id: 'p',
			runs: [{ text: '', noteMark: 'footnote' }, { text: 'text' }],
			permissions: [{ id: '1', group: 'everyone', from, to: 5 }],
		});
		expect(allowed([numbered(0)], [numbered(1)])).toBe(true);
		expect(allowed([numbered(0)], [paragraph('text', [0, 4])])).toBe(false);
	});
	it('refuses an added or removed story', () => {
		expect(storyChangeAllowed('noteParts', note(...before), '{}', everyone)).toBe(false);
	});
	it('finds editable text in table cells', () => {
		const table = (cell: Block) =>
			({ type: 'table', id: 't', rows: [[{ paragraphs: [cell] }]] }) as unknown as Block;
		expect(hasEditableText([table(paragraph('a', [0, 1]))], everyone)).toBe(true);
		expect(hasEditableText([table(paragraph('a'))], everyone)).toBe(false);
	});
});
