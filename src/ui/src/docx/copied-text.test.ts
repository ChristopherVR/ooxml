// @vitest-environment jsdom
// Text copied in one document and pasted in another: what it names by an id comes with it.
import type { Block, Paragraph } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import {
	blocksText,
	copyText,
	NOTE_PICTURE,
	notesShown,
	pasteAfter,
	placeOf,
	sourcePackage,
	targetPackage,
} from './__fixtures__/copied-text';
import { openPackage, openStory, picturesIn, setUpEditors } from './__fixtures__/picture-stories';
import { editorBindings } from './editor-commands';
import { applyPasteOption, pastePayload } from './paste-options';
import { stubTextLayout } from './text-layout.fixtures';

setUpEditors();
stubTextLayout();

const open = async () => ({
	from: await openPackage(await sourcePackage()),
	to: await openPackage(await targetPackage()),
});
const withText = (blocks: readonly Block[], text: string) =>
	(blocks as Paragraph[]).filter((block) => blocksText([block]).includes(text));
/** What the note references of `view` say: their kind, id and shown number. */
const references = (view: EditorView) => {
	const found: string[] = [];
	view.state.doc.descendants((node) => {
		if (node.type.name === 'noteReference')
			found.push(`${node.attrs.kind} ${node.attrs.id} ${node.attrs.number}`);
	});
	return found;
};
const press = (view: EditorView, key: 'Mod-z' | 'Mod-y') =>
	editorBindings[key]!(view.state, view.dispatch, view);
const TARGET = ['target one', 'target two'];
const SOURCE = ['source one', 'source two boldlink[picture]', 'source end'];

describe('notes of copied text', () => {
	it('come along as notes of their own, and those of the target stay', async () => {
		const { from, to } = await open();
		pasteAfter(to.view, 'Target end', copyText(from.view, 'First', ' done.'));
		expect(references(to.view)).toEqual([
			'footnote 1 1',
			'footnote 2 2',
			'footnote 3 3',
			'footnote 4 4',
			'endnote 1 1',
		]);
		const { model, loaded, zip } = await to.save();
		expect(notesShown(model)).toEqual([...TARGET, ...SOURCE]);
		const { runs } = model.footnotes!.find(({ id }) => id === '4')!.blocks[0] as Paragraph;
		expect(runs.find(({ text }) => text === 'bold')).toMatchObject({ bold: true });
		expect(runs.find(({ text }) => text === 'link')?.link).toMatchObject({
			href: 'https://example.com/note',
		});
		const [picture] = picturesIn(model.footnotes!.flatMap(({ blocks }) => blocks));
		expect(loaded.media!.get(picture!.partName)).toEqual(NOTE_PICTURE);
		const part = await zip.file('word/footnotes.xml')!.async('string');
		const ids = [...part.matchAll(/<w:footnote [^>]*w:id="(-?\d+)"/g)].map(([, id]) => id);
		expect(new Set(ids).size).toBe(ids.length);
		expect(to.errors).toEqual([]);
	});

	it('are new ones for each paste, which undo and redo take away and bring back', async () => {
		const { from, to } = await open();
		const html = copyText(from.view, 'First', ' second');
		pasteAfter(to.view, 'Target end', html);
		pasteAfter(to.view, 'Target end', html);
		expect(new Set(references(to.view)).size).toBe(4);
		expect(notesShown((await to.save()).model)).toEqual([...TARGET, SOURCE[0], SOURCE[0]]);
		while (press(to.view, 'Mod-z'));
		expect(notesShown((await to.save()).model)).toEqual(TARGET);
		while (press(to.view, 'Mod-y'));
		expect(notesShown((await to.save()).model)).toEqual([...TARGET, SOURCE[0], SOURCE[0]]);
	});

	it('stay with Merge Formatting, and are their numbers with Keep Text Only', async () => {
		const { from, to } = await open();
		const html = copyText(from.view, 'First', ' second');
		pasteAfter(to.view, 'Target end', '');
		pastePayload(to.view, { html, text: 'First1 second' }, 'source');
		expect(applyPasteOption(to.view, 'merge')).toBe(true);
		expect(notesShown((await to.save()).model)).toEqual([...TARGET, SOURCE[0]]);
		expect(applyPasteOption(to.view, 'text')).toBe(true);
		const { model } = await to.save();
		expect(notesShown(model)).toEqual(TARGET);
		expect(blocksText([model.blocks.at(-1)!])).toBe('Target endFirst1 second');
	});

	it('are copied in their own document, and moved with text that is cut', async () => {
		const { from } = await open();
		pasteAfter(from.view, 'Source end', copyText(from.view, 'First', ' second'));
		expect(references(from.view)).toEqual([
			'footnote 1 1',
			'footnote 2 2',
			'endnote 1 1',
			'footnote 3 3',
		]);
		const html = copyText(from.view, 'First', ' second', true);
		pasteAfter(from.view, 'Source end', html);
		pasteAfter(from.view, 'Source end', html);
		// The first paste has the note that was cut, the second one a copy of it.
		expect(references(from.view).map((each) => each.split(' ')[1])).toEqual([
			'2',
			'1',
			'4',
			'1',
			'3',
		]);
		const { model } = await from.save();
		expect(notesShown(model)).toEqual([SOURCE[1], SOURCE[2], SOURCE[0], SOURCE[0], SOURCE[0]]);
	});

	it('are those of the time of the copy, also when another file is open there since', async () => {
		const { from, to } = await open();
		const html = copyText(from.view, 'First', ' second');
		await from.editor.load(await targetPackage());
		pasteAfter(to.view, 'Target end', html);
		expect(notesShown((await to.save()).model)).toEqual([...TARGET, SOURCE[0]]);
	});

	it.each(['header', 'footnote'] as const)('are left out in a %s, as in Word', async (story) => {
		const { from, to } = await open();
		const html = copyText(from.view, 'First', ' done.');
		const view = openStory(to, story);
		pasteAfter(view, story === 'header' ? 'Header' : 'target one', html);
		expect(view.state.doc.textContent).toContain('First second third done.');
		expect(references(view)).toEqual([]);
		expect(notesShown((await to.save()).model)).toHaveLength(2);
	});

	it.each([
		[
			'of another page',
			'<p>x<sup data-docx-note-kind="footnote" data-docx-note-id="2">2</sup>y</p>',
		],
		[
			'in the context of a slice',
			'<p data-pm-slice=\'1 1 ["paragraph",{"contentControl":{"id":"1"}}]\'>x<sup data-docx-note-kind="footnote" data-docx-note-id="2">2</sup>y</p>',
		],
		[
			'with a made up name of a copy',
			'<p data-docx-copy="1-1-1">x<sup data-docx-note-kind="footnote" data-docx-note-id="2">2</sup>y</p>',
		],
	])('%s are never a note of the document: the number is text', async (_name, html) => {
		const { to } = await open();
		pasteAfter(to.view, 'Target end', html);
		expect(references(to.view)).toHaveLength(2);
		const { model } = await to.save();
		expect(notesShown(model)).toEqual(TARGET);
		const last = model.blocks.at(-1) as Paragraph;
		expect(blocksText([last])).toBe('Target endx2y');
		expect(last.runs.find(({ text }) => text === '2')).toMatchObject({
			verticalAlign: 'superscript',
		});
	});
});

describe('comments and bookmarks of copied text', () => {
	it('come along when the whole range was copied', async () => {
		const { from, to } = await open();
		pasteAfter(to.view, 'Target end', copyText(from.view, 'Pre ', ' post'));
		pasteAfter(to.view, 'Target end', copyText(from.view, 'Mark ', ' over'));
		const { model } = await to.save();
		expect(model.comments!.map(({ author, text }) => [author, text])).toEqual([
			['Bob', 'target comment'],
			['Ann', 'source comment'],
			['Zed', 'second'],
		]);
		expect(new Set(model.comments!.map(({ id }) => id)).size).toBe(3);
		const [holding] = withText(model.blocks, 'commented post');
		expect(holding!.runs.find(({ text }) => text === 'commented')!.commentIds).toHaveLength(2);
		expect(JSON.stringify(withText(model.blocks, 'marked'))).toContain('"Here"');
	});

	it('stay behind when a part of it was', async () => {
		const { from, to } = await open();
		pasteAfter(to.view, 'Target end', copyText(from.view, 'comm'));
		pasteAfter(to.view, 'Target end', copyText(from.view, 'mark'));
		const { model } = await to.save();
		expect(model.comments).toHaveLength(1);
		expect(JSON.stringify(model.blocks)).not.toContain('"Here"');
	});
});

describe('styles, lists and formatting of copied text', () => {
	it('brings a style that is missing with the one it is based on, and uses one that is there', async () => {
		const { from, to } = await open();
		pasteAfter(to.view, 'Target end', copyText(from.view, 'First', 'A heading'));
		const { model } = await to.save();
		const [called] = withText(model.blocks, 'Called out');
		expect(called).toMatchObject({ align: 'center' });
		const styles = model.paragraphStyles!.styles;
		const callout = styles[called!.style!]!;
		expect(callout.name).toBe('Callout');
		expect(styles[callout.basedOn!]?.name).toBe('Base Style');
		expect(withText(model.blocks, 'A heading')[0]!.style).toBe('Heading1');
		expect(model.characterStyles!.styles.Heading1!.formatting.color).toBe('#0000FF');
	});

	it('brings the list once, beside those of the target', async () => {
		const { from, to } = await open();
		const html = copyText(from.view, 'item one', 'item two');
		pasteAfter(to.view, 'Target end', html);
		pasteAfter(to.view, 'item two', html);
		const { model } = await to.save();
		const listOf = (text: string) =>
			withText(model.blocks, text).map(({ numbering }) => numbering?.numId);
		const [own] = listOf('target item');
		const pasted = new Set(listOf('item two'));
		expect(pasted.size).toBe(1);
		expect(pasted.has(own)).toBe(false);
		const { nums, abstractNums } = model.numberingCatalog!;
		const list = nums[[...pasted][0]!]!;
		expect(abstractNums[list.abstractNumId]!.levels[0]).toMatchObject({ numFmt: 'upperLetter' });
	});

	it('keeps tracked changes under ids of their own, and block controls', async () => {
		const { from } = await open();
		pasteAfter(from.view, 'Source end', copyText(from.view, 'Tracked ', 'Controlled'));
		const ids: string[] = [];
		from.view.state.doc.descendants((node) => {
			for (const { type, attrs } of node.marks)
				if (/^(?:insertion|deletion)$/.test(type.name)) ids.push(attrs.id);
		});
		// Accepting one of two with the same id would accept both.
		expect([ids.length, new Set(ids).size]).toEqual([4, 4]);
		const { model } = await from.save();
		const revisions = withText(model.blocks, 'Tracked ').map(({ runs }) =>
			runs.flatMap(({ revision, text }) => (revision ? [{ ...revision, text }] : [])),
		);
		expect(revisions).toHaveLength(2);
		for (const each of revisions)
			expect(each).toMatchObject([
				{ kind: 'insert', author: 'Rev', text: 'added' },
				{ kind: 'delete', author: 'Rev', text: 'removed' },
			]);
		const controls = withText(model.blocks, 'Controlled').map(
			({ contentControl }) => contentControl,
		);
		expect(controls.map((control) => control?.alias)).toEqual(['Block', 'Block']);
		expect(new Set(controls.map((control) => control?.id)).size).toBe(2);
	});

	it('goes on in the text that was there with the look it had', async () => {
		const { from, to } = await open();
		const html = copyText(from.view, 'Called out', 'A heading');
		pasteAfter(to.view, 'Target e', html);
		const { model } = await to.save();
		expect(withText(model.blocks, 'A heading')[0]).toMatchObject({ type: 'paragraph' });
		expect(withText(model.blocks, 'A headingnd')[0]!.style).toBeUndefined();
		expect(placeOf(to.view, 'nd')).toBeGreaterThan(0);
	});
});
