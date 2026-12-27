import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import type { LayoutBlock, LayoutParagraph } from './input';
import { noteStorySpacing } from './note-spacing';

const note = (
	before: number,
	after: number,
	extra: Partial<LayoutParagraph> = {},
): LayoutParagraph => ({
	kind: 'paragraph',
	id: `${before}-${after}`,
	runs: [{ text: 'note' }],
	styleId: 'FootnoteText',
	spacingBeforeTwips: twips(before),
	spacingAfterTwips: twips(after),
	...extra,
});
const shown = (blocks: readonly LayoutBlock[]) =>
	blocks.map((block) =>
		block.kind === 'paragraph' ? [block.spacingBeforeTwips, block.spacingAfterTwips] : undefined,
	);

// Word 16.0.20625 lays the notes out as one story (96 documents, modes 14 and 15).
describe('spacing between notes', () => {
	it('shows the larger of the space after a note and the space before the next', () => {
		expect(shown(noteStorySpacing([note(120, 0)], note(0, 200), undefined, false))).toEqual([
			[0, 0],
		]);
		expect(shown(noteStorySpacing([note(240, 0)], note(0, 100), undefined, false))).toEqual([
			[140, 0],
		]);
	});

	it('adds the two up with doNotUseHTMLParagraphAutoSpacing', () => {
		const blocks = [note(120, 40)];
		expect(noteStorySpacing(blocks, note(0, 200), undefined, true)[0]).toBe(blocks[0]);
	});

	it('leaves the spacing inside a note to the stack, and the first note its space before', () => {
		const blocks = [note(100, 160), note(100, 160)];
		const result = noteStorySpacing(blocks, undefined, undefined, false);
		expect(result[0]).toBe(blocks[0]);
		expect(result[1]).toBe(blocks[1]);
	});

	it('compares contextual spacing across notes and inside one', () => {
		const contextual = { contextualSpacing: true };
		const blocks = [note(100, 160, contextual), note(100, 160, contextual)];
		const next = note(100, 160, contextual);
		expect(shown(noteStorySpacing(blocks, undefined, next, false))).toEqual([
			[100, 0],
			[0, 0],
		]);
		expect(
			shown(noteStorySpacing([note(100, 160, { styleId: 'Other' })], next, next, false)),
		).toEqual([[0, 160]]);
	});

	it('drops automatic space before only at the top of the first note', () => {
		const auto = { spacingBeforeAuto: true, spacingAfterAuto: true } as const;
		expect(shown(noteStorySpacing([note(280, 280, auto)], undefined, undefined, false))).toEqual([
			[0, 280],
		]);
		expect(shown(noteStorySpacing([note(280, 280, auto)], note(0, 0), undefined, false))).toEqual([
			[280, 280],
		]);
	});
});
