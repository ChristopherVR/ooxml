// @vitest-environment jsdom
// A bookmark and a comment on the same text, in the full editor: each follows its own rules
// (range-rules.ts) through typing at the edges and inside, deleting all of the text, undo,
// splitting and joining the paragraph, and a cut and paste, and both save where they are.
import { afterEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from 'ooxml-core/docx';
import { joinBackward, splitBlock } from 'prosemirror-commands';
import { undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement } from './index';
import './index';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** "aaa bbb ccc" with "bbb" bookmarked as `bm` and commented by comment 0. */
const BOTH =
	`<w:p>${run('aaa ')}<w:bookmarkStart w:id="1" w:name="bm"/><w:commentRangeStart w:id="0"/>` +
	`${run('bbb')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>` +
	`<w:bookmarkEnd w:id="1"/>${run(' ccc')}</w:p><w:p>${run('Next')}</w:p>`;

async function docx(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${BOTH}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/comments.xml',
		`<w:comments ${NS}><w:comment w:id="0" w:author="A"><w:p>${run('note')}</w:p></w:comment></w:comments>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) editor.remove();
});
async function open() {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = (await loadDocx(await docx())).model;
	document.body.append(editor);
	editors.push(editor);
	const view = (editor as unknown as { view: EditorView }).view;
	/** The saved paragraphs: `[bm`/`bm]` at the bookmark, `{c`/`c}` at the comment range. */
	const saved = async () => {
		const xml = await (
			await JSZip.loadAsync(await editor.saveBytes())
		)
			.file('word/document.xml')!
			.async('string');
		const names = new Map<string, string>();
		return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(([paragraph]) =>
			[
				...paragraph.matchAll(
					/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"\/>|<w:bookmarkEnd w:id="(\d+)"\/>|<w:commentRange(Start|End) w:id="\d+"\/>|<w:t[^>]*>([^<]*)<\/w:t>/g,
				),
			]
				.map(([, id, name, end, comment, text]) => {
					if (name) return (names.set(id!, name), `[${name}`);
					if (end) return `${names.get(end)}]`;
					if (comment) return comment === 'Start' ? '{c' : 'c}';
					return text;
				})
				.join(''),
		);
	};
	const comments = () => editor.documentModel!.comments ?? [];
	const at = (text: string) => {
		let found = -1;
		view.state.doc.descendants((node, pos) => {
			if (found < 0 && node.isText && node.text!.includes(text))
				found = pos + node.text!.indexOf(text);
			return found < 0;
		});
		return found;
	};
	const select = (from: number, to = from) =>
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
	return { editor, view, saved, comments, at, select };
}

describe('a bookmark and a comment on the same text', () => {
	it('take text typed at the start in the bookmark only, inside in both, at the end in neither', async () => {
		const { view, saved, at } = await open();
		view.dispatch(view.state.tr.insertText('X', at('bbb')));
		view.dispatch(view.state.tr.insertText('Y', at('bbb') + 1));
		view.dispatch(view.state.tr.insertText('Z', at('bYbb') + 4));
		expect((await saved())[0]).toBe('aaa [bmX{cbYbbc}bm]Z ccc');
	});

	it('are both deleted with all of the text, and both come back on undo', async () => {
		const { view, saved, comments, at } = await open();
		const from = at('bbb');
		view.dispatch(view.state.tr.delete(from, from + 3));
		expect(comments()).toHaveLength(0);
		expect((await saved())[0]).toBe('aaa  ccc');
		undo(view.state, view.dispatch);
		expect(comments()).toHaveLength(1);
		expect((await saved())[0]).toBe('aaa [bm{cbbbc}bm] ccc');
	});

	it('both span the two paragraphs of a split inside them, and one again after the join', async () => {
		const { view, saved, at, select } = await open();
		select(at('bbb') + 1);
		splitBlock(view.state, view.dispatch);
		expect((await saved()).slice(0, 2)).toEqual(['aaa [bm{cb', 'bbc}bm] ccc']);
		select(view.state.doc.child(0).nodeSize + 1);
		joinBackward(view.state, view.dispatch);
		expect((await saved()).slice(0, 2)).toEqual(['aaa [bm{cbbbc}bm] ccc', 'Next']);
	});

	it('both move with their text when it is cut and pasted', async () => {
		const { view, saved, comments, at, select } = await open();
		const from = at('bbb');
		const slice = view.state.doc.slice(from, from + 3);
		select(from, from + 3);
		view.dispatch(view.state.tr.deleteSelection().setMeta('uiEvent', 'cut'));
		expect(comments()).toHaveLength(1);
		select(at('Next') + 4);
		view.dispatch(view.state.tr.replaceSelection(slice).setMeta('uiEvent', 'paste'));
		expect(comments()).toHaveLength(1);
		expect(await saved()).toEqual(['aaa  ccc', 'Next[bm{cbbbc}bm]']);
	});
});
