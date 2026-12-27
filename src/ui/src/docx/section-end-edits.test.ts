// @vitest-environment jsdom
// The break of a section stays behind the text it was behind (measured with Word's COM automation:
// Enter in "First part", which ends a section, makes two paragraphs before one break, and what is
// joined to it from before gets the break).
import { joinBackward, joinForward, splitBlock } from 'prosemirror-commands';
import { redo, undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { expect, it } from 'vitest';
import { blocksText, pasteAfter, placeOf } from './__fixtures__/copied-text';
import {
	openPackage,
	packageOf,
	paragraph,
	setUpEditors,
	textRun,
} from './__fixtures__/picture-stories';

setUpEditors();

/** "Lead", "First part" that ends a section, "Next" and "Tail", as the saved paragraphs. */
async function open() {
	const { view, save } = await openPackage(
		await packageOf({
			body:
				paragraph(textRun('Lead')) +
				paragraph(`<w:pPr><w:sectPr/></w:pPr>${textRun('First part')}`) +
				paragraph(textRun('Next')) +
				paragraph(textRun('Tail')) +
				'<w:sectPr/>',
			bodyRels: '',
		}),
	);
	const lines = async () => {
		const { blocks, sections } = (await save()).model;
		return blocks.map((block) => {
			const isEnd = sections?.slice(0, -1).some(({ endsAtBlockId }) => endsAtBlockId === block.id);
			return `${blocksText([block])}${isEnd ? '§' : ''}`;
		});
	};
	return { view, lines };
}
const caret = (view: EditorView, text: string, offset = 0) =>
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, placeOf(view, text) + offset)),
	);
const enter = (offset: number) => (view: EditorView) => {
	caret(view, 'First part', offset);
	splitBlock(view.state, view.dispatch);
};
const backspace = (text: string) => (view: EditorView) => {
	caret(view, text);
	joinBackward(view.state, view.dispatch);
};

it.each<[string, (view: EditorView) => void, string[]]>([
	['Enter in it', enter(5), ['Lead', 'First', ' part§', 'Next', 'Tail']],
	['Enter at its start', enter(0), ['Lead', '', 'First part§', 'Next', 'Tail']],
	['Enter at its end', enter(10), ['Lead', 'First part', '§', 'Next', 'Tail']],
	[
		'paragraphs pasted into it',
		(view) => pasteAfter(view, 'First', '<p>one</p><p>two</p>'),
		['Lead', 'Firstone', 'two part§', 'Next', 'Tail'],
	],
	['Backspace at its start', backspace('First part'), ['LeadFirst part§', 'Next', 'Tail']],
	[
		'Delete at the end of the paragraph before',
		(view) => {
			caret(view, 'Lead', 4);
			joinForward(view.state, view.dispatch);
		},
		['LeadFirst part§', 'Next', 'Tail'],
	],
	[
		'a deletion from the paragraph before into it',
		(view) =>
			view.dispatch(view.state.tr.delete(placeOf(view, 'Lead') + 2, placeOf(view, 'First') + 5)),
		['Le part§', 'Next', 'Tail'],
	],
	['Backspace after it', backspace('Next'), ['Lead', 'First partNext§', 'Tail']],
])('keeps the end of a section after %s, and an undo', async (_name, edit, after) => {
	const { view, lines } = await open();
	const before = ['Lead', 'First part§', 'Next', 'Tail'];
	expect(await lines()).toEqual(before);
	edit(view);
	expect(await lines()).toEqual(after);
	undo(view.state, view.dispatch);
	expect(await lines()).toEqual(before);
	redo(view.state, view.dispatch);
	expect(await lines()).toEqual(after);
});
