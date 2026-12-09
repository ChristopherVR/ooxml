// @vitest-environment jsdom
import JSZip from 'jszip';
import { closeHistory } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor } from './index';
import { acceptAllChanges } from './review-commands';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});
afterEach(() => document.body.replaceChildren());

const bookmark = (id: string, name: string, text: string) =>
	`<w:bookmarkStart w:id="${id}" w:name="${name}"/><w:r><w:t>${text}</w:t></w:r><w:bookmarkEnd w:id="${id}"/>`;
// 90: a heading whose _Toc bookmark starts in the deleted text and ends in the kept text.
const BODY =
	`<w:p>${bookmark('1', 'First', 'Alpha')}<w:r><w:t xml:space="preserve"> one two three</w:t></w:r></w:p>` +
	`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">Beta </w:t></w:r><w:bookmarkStart w:id="2" w:name="_Toc1"/><w:r><w:t xml:space="preserve">gone words </w:t></w:r><w:r><w:t>kept words</w:t></w:r><w:bookmarkEnd w:id="2"/>${bookmark('3', 'Last', 'tail')}</w:p>`;

async function deleteAcross(tracked: boolean): Promise<string> {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	if (tracked) editor.customization = { forceTrackChanges: { restoreOnSave: true } };
	document.body.append(editor);
	await editor.load(await docx(BODY));
	const view = (editor as unknown as { view: EditorView }).view;
	let from = -1,
		to = -1;
	view.state.doc.descendants((node, pos) => {
		if (!node.isText) return;
		const text = node.text!;
		if (text.includes(' one')) from = pos + text.indexOf(' one') + 4;
		if (text.includes('gone words ')) to = pos + text.indexOf('gone words ') + 'gone words '.length;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
	view.dispatch(view.state.tr.deleteSelection());
	if (tracked) {
		view.dispatch(closeHistory(view.state.tr));
		acceptAllChanges(view, { authors: ['Ann'] });
	}
	const zip = await JSZip.loadAsync(await editor.saveBytes());
	return zip.file('word/document.xml')!.async('string');
}
const names = (xml: string) =>
	[...xml.matchAll(/<w:bookmarkStart [^>]*w:name="([^"]*)"/g)].map((match) => match[1]);

describe('accepting a deletion across a paragraph mark', () => {
	it('keeps the bookmarks of both paragraphs, as the same deletion untracked does', async () => {
		const plain = await deleteAcross(false);
		expect(names(plain)).toEqual(['First', '_Toc1', 'Last']);
		const accepted = await deleteAcross(true);
		expect(names(accepted)).toEqual(['First', '_Toc1', 'Last']);
		// The bookmark that started in the deleted text starts where the deletion was.
		expect(accepted).toMatch(
			/ one<\/w:t><\/w:r><w:bookmarkStart w:id="\d+" w:name="_Toc1"\/><w:r><w:t[^>]*>kept words<\/w:t><\/w:r><w:bookmarkEnd/,
		);
	});
});
