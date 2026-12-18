// @vitest-environment jsdom
import JSZip from 'jszip';
import { closeHistory } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest';
import { loadDocx } from 'ooxml-core/docx';
import { DocxEditorElement, registerDocxEditor } from './index';
import { acceptAllChanges, collectRevisionRanges } from './review-commands';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});
// The next file in this worker shares the document.
afterAll(() => void Reflect.deleteProperty(document, 'execCommand'));
afterEach(() => document.body.replaceChildren());

const bookmark = (id: string, name: string, text: string) =>
	`<w:bookmarkStart w:id="${id}" w:name="${name}"/><w:r><w:t>${text}</w:t></w:r><w:bookmarkEnd w:id="${id}"/>`;
// 90: a heading whose _Toc bookmark starts in the deleted text and ends in the kept text.
const BODY =
	`<w:p>${bookmark('1', 'First', 'Alpha')}<w:r><w:t xml:space="preserve"> one two three</w:t></w:r></w:p>` +
	`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">Beta </w:t></w:r><w:bookmarkStart w:id="2" w:name="_Toc1"/><w:r><w:t xml:space="preserve">gone words </w:t></w:r><w:r><w:t>kept words</w:t></w:r><w:bookmarkEnd w:id="2"/>${bookmark('3', 'Last', 'tail')}</w:p>`;

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** The body as a package; `tracked` turns Track Changes on in settings.xml, as Word saves it. */
function packageOf(tracked: boolean): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${BODY}<w:sectPr/></w:body></w:document>`,
	);
	if (tracked) zip.file('word/settings.xml', `<w:settings ${NS}><w:trackRevisions/></w:settings>`);
	return zip.generateAsync({ type: 'uint8array' });
}

async function deleteAcross(tracked: boolean): Promise<Uint8Array> {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	document.body.append(editor);
	await editor.load(await packageOf(tracked));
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
		// The deletion is recorded: the deleted text and the first paragraph's mark.
		const kinds = collectRevisionRanges(view.state.doc).map((range) => range.kind);
		expect(kinds).toContain('delete');
		expect(kinds).toContain('paragraphMark');
		view.dispatch(closeHistory(view.state.tr));
		acceptAllChanges(view, { authors: ['Ann'] });
		expect(collectRevisionRanges(view.state.doc)).toEqual([]);
	}
	return editor.saveBytes();
}
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
/** Each bookmark's name, with whether its end is in the document too. */
function bookmarks(xml: string): { name: string; closed: boolean }[] {
	return [...xml.matchAll(/<w:bookmarkStart [^>]*w:id="([^"]*)"[^>]*w:name="([^"]*)"/g)].map(
		([, id, name]) => ({
			name: name!,
			closed: new RegExp(`<w:bookmarkEnd [^>]*w:id="${id}"`).test(xml),
		}),
	);
}
const names = (xml: string) => bookmarks(xml).map((bookmark) => bookmark.name);

describe('accepting a deletion across a paragraph mark', () => {
	it('keeps the bookmarks of both paragraphs, as the same deletion untracked does', async () => {
		const plain = await documentXml(await deleteAcross(false));
		expect(names(plain)).toEqual(['First', '_Toc1', 'Last']);
		const saved = await deleteAcross(true);
		const accepted = await documentXml(saved);
		expect(names(accepted)).toEqual(['First', '_Toc1', 'Last']);
		expect(bookmarks(accepted).every((bookmark) => bookmark.closed)).toBe(true);
		// The bookmark that started in the deleted text starts where the deletion was.
		expect(accepted).toMatch(
			/ one<\/w:t><\/w:r><w:bookmarkStart w:id="\d+" w:name="_Toc1"\/><w:r><w:t[^>]*>kept words<\/w:t><\/w:r><w:bookmarkEnd/,
		);
		// Both ends survive a reopen and another save.
		const reopened = await loadDocx(saved);
		const again = await documentXml(await reopened.save(reopened.model));
		expect(bookmarks(again)).toEqual([
			{ name: 'First', closed: true },
			{ name: '_Toc1', closed: true },
			{ name: 'Last', closed: true },
		]);
	});
});
