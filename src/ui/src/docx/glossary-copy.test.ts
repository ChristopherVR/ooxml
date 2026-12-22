// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { createDocument, type Paragraph, type TextRun } from 'ooxml-core/docx';
import { paragraphAnchors, type TextAnchor } from 'ooxml-core/docx/ui';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { withoutOutsideFields } from './glossary-copy';
import { modelToDoc } from './model-adapter';

const complex = (instr: string, id: string): TextRun[] => [
	{ text: '', fieldChar: 'begin', fieldInstanceId: id },
	{ text: '', fieldCode: instr, fieldInstanceId: id },
	{ text: '', fieldChar: 'separate', fieldInstanceId: id },
	{ text: 'shown', field: { instr }, fieldInstanceId: id },
	{ text: '', fieldChar: 'end', fieldInstanceId: id },
];
const contentOf = (runs: TextRun[], bookmarked: string) => {
	const at = runs.findIndex(({ text }) => text === bookmarked);
	// A field marker counts as one character.
	const offset = runs.slice(0, at).reduce((sum, { text }) => sum + (text.length || 1), 0);
	const anchors: TextAnchor[] = [
		{ name: 'Mark', edge: 'start', offset },
		{ name: 'Mark', edge: 'end', offset: offset + bookmarked.length },
	];
	const paragraph: Paragraph = {
		type: 'paragraph',
		id: 'a',
		runs,
		bookmarks: ['Mark'],
		bookmarkAnchors: paragraphAnchors(runs, anchors),
	};
	return modelToDoc({ ...createDocument(), blocks: [paragraph] }).content;
};
const marked = (content: ReturnType<typeof contentOf>) => {
	const paragraph = content.firstChild!;
	const [start, end] = paragraph.attrs[BOOKMARK_ANCHORS] as TextAnchor[];
	return paragraph.textBetween(start!.offset, end!.offset);
};

describe('fields of a building block that reach outside the document', () => {
	it('leave their result, with a bookmark after or on it where it was', () => {
		const runs = [...complex('INCLUDETEXT "x"', '1'), { text: 'after' }];
		for (const text of ['shown', 'after']) {
			const onReduced = vi.fn();
			const content = withoutOutsideFields(contentOf(runs, text), onReduced);
			expect(content.firstChild!.textContent).toBe('shownafter');
			expect(marked(content)).toBe(text);
			expect(onReduced).toHaveBeenCalled();
		}
	});

	it('do not move a bookmark by the markers of a field that stays', () => {
		const runs = [...complex('DDEAUTO a b', '1'), ...complex('PAGE', '2'), { text: 'after' }];
		const content = withoutOutsideFields(contentOf(runs, 'after'), () => {});
		expect(marked(content)).toBe('after');
	});

	it('are the only reason to change anything', () => {
		const onReduced = vi.fn();
		const content = contentOf([...complex('PAGE', '1'), { text: 'after' }], 'after');
		expect(withoutOutsideFields(content, onReduced)).toBe(content);
		expect(onReduced).not.toHaveBeenCalled();
	});
});
