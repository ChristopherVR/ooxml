import { describe, expect, it } from 'vitest';
import { withoutBookmarks } from './bookmark-removal';
import type { Block, Paragraph, TextRun } from './model';
import { anchorsCurrent, paragraphAnchors } from './text-anchors';

const marked = (id: string, runs: TextRun[], ...names: string[]): Paragraph => ({
	type: 'paragraph',
	id,
	runs,
	bookmarks: names,
	bookmarkAnchors: paragraphAnchors(
		runs,
		names.flatMap((name) => [
			{ name, edge: 'start' as const, offset: 0 },
			{ name, edge: 'end' as const, offset: 1 },
		]),
	),
});
const box = (blocks: Block[]): TextRun => ({
	text: '',
	image: { widthPx: 1, heightPx: 1, textBoxContent: { blocks } } as NonNullable<TextRun['image']>,
});
const names = (paragraph: Paragraph) => [
	paragraph.bookmarks,
	paragraph.bookmarkAnchors?.anchors.map(({ name, edge }) => `${edge} ${name}`),
];

describe('withoutBookmarks', () => {
	it('takes both edges and the name, and leaves an empty list of anchors that is current', () => {
		const [first] = withoutBookmarks(
			[marked('p', [{ text: 'ab' }], 'gone')],
			(name) => name === 'gone',
		) as Paragraph[];
		expect(names(first!)).toEqual([[], []]);
		expect(anchorsCurrent(first!.runs, first!.bookmarkAnchors)).toBe(true);
	});

	it('goes into text boxes and keeps the anchors around them exact', () => {
		const inner = marked('i', [{ text: 'x' }], 'gone', 'kept');
		const outer = marked('p', [{ text: 'a' }, box([inner])], 'around');
		const [first] = withoutBookmarks([outer], (name) => name === 'gone') as Paragraph[];
		expect(names(first!)).toEqual([['around'], ['start around', 'end around']]);
		expect(anchorsCurrent(first!.runs, first!.bookmarkAnchors)).toBe(true);
		const [left] = first!.runs[1]!.image!.textBoxContent!.blocks as Paragraph[];
		expect(names(left!)).toEqual([['kept'], ['start kept', 'end kept']]);
	});

	it('does not make anchors exact that were not, and returns blocks without the name as they are', () => {
		const stale = { ...marked('p', [{ text: 'ab' }], 'gone', 'kept'), runs: [{ text: 'changed' }] };
		const [first] = withoutBookmarks([stale], (name) => name === 'gone') as Paragraph[];
		expect(anchorsCurrent(first!.runs, first!.bookmarkAnchors)).toBe(false);
		const blocks: Block[] = [stale];
		expect(withoutBookmarks(blocks, () => false)).toBe(blocks);
	});
});
