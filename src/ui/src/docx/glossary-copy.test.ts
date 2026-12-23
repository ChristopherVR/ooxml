// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import {
	createDocument,
	ensureListDefinition,
	type DocumentModel,
	type GlossaryEntry,
	type Paragraph,
	type TextRun,
} from 'ooxml-core/docx';
import { paragraphAnchors, type TextAnchor } from 'ooxml-core/docx/ui';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { copyListedEntry, withoutOutsideFields } from './glossary-copy';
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

describe('a building block made in this document', () => {
	const item = (numId: number): Paragraph => ({
		type: 'paragraph',
		id: `p${numId}`,
		runs: [{ text: 'item' }],
		numbering: { numId, level: 0 },
	});
	/** An entry with an item of each of `lists`, copied in a shared document whose one list is 1. */
	function copied(...lists: number[]) {
		const entry: GlossaryEntry = {
			name: 'Steps',
			gallery: 'docParts',
			category: 'General',
			blocks: lists.map(item),
		};
		const { catalog } = ensureListDefinition(undefined, 'bullet');
		const model: DocumentModel = {
			...createDocument(),
			numberingCatalog: { ...catalog, shared: ['3'] },
			glossary: [entry],
		};
		const { blocks, partial } = copyListedEntry(entry, 'x', model, modelToDoc(model), {});
		return [blocks.map((block) => (block as Paragraph).numbering?.numId), partial];
	}

	it('keeps the lists that the document has, and one that its file names', () => {
		expect(copied(1, 3, 0)).toEqual([[1, 3, 0], false]);
	});

	it.each([
		['made before its document joined a room, which left it behind', 2],
		['of a room that the document was in before', 1_500_000_001],
	])('leaves out a list %s, and says so', (_name, numId) => {
		expect(copied(1, numId)).toEqual([[1, undefined], true]);
	});
});
