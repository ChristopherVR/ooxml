// @vitest-environment jsdom
import JSZip from 'jszip';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { afterEach, beforeAll, expect, it } from 'vitest';
import { collectRevisionRanges } from 'ooxml-core/docx/ui';
import { DocxEditorElement, registerDocxEditor } from './index';
import { rejectAllChanges } from './review-commands';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});
afterEach(() => document.body.replaceChildren());

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// A caption number cross-referenced as « 3‑7 » (its non-breaking hyphen a run of its own), and
// an empty run in the field code, which the editor does not keep: written again, the paragraph
// would lose it.
const LATER =
	'<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' +
	'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r>' +
	'<w:r w:rsidR="009D0819"><w:rPr><w:rtl/></w:rPr></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
	'<w:r><w:t>3</w:t></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
const BODY = `<w:p><w:r><w:t>First paragraph here.</w:t></w:r></w:p>${LATER}`;
/** A document with `body`; `tracked` turns on Track Changes in its settings (`w:trackRevisions`). */
async function file(body: string, tracked = false): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Note one.</w:t></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Note two.</w:t></w:r></w:p></w:footnote></w:footnotes>`,
	);
	zip.file(
		'word/settings.xml',
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:settings xmlns:w="${W}">${tracked ? '<w:trackRevisions/>' : ''}</w:settings>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
for (const tracked of [false, true])
	it(`keeps a paragraph whose note a new note renumbers as it was${tracked ? ', the insertion rejected' : ''}`, async () => {
		// 3017: a paragraph holding a later note reference was written again from the editor (an
		// empty run dropped, run properties rewritten) when a note inserted before it renumbered it.
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.reviewAuthor = 'Ann';
		document.body.append(editor);
		await editor.load(await file(BODY, tracked));
		const view = (editor as unknown as { view: EditorView }).view;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 3)));
		view.focus();
		view.dom.dispatchEvent(
			new KeyboardEvent('keydown', {
				key: 'f',
				ctrlKey: true,
				altKey: true,
				bubbles: true,
				cancelable: true,
			}),
		);
		const labels: string[] = [];
		view.state.doc.descendants((node) => {
			if (node.type.name === 'noteReference') labels.push(String(node.attrs.label));
		});
		expect(labels).toEqual(['1', '2']);
		if (tracked) {
			expect(collectRevisionRanges(view.state.doc).map(({ kind }) => kind)).toContain('insert');
			view.dispatch(closeHistory(view.state.tr));
			expect(rejectAllChanges(view, { authors: ['Ann'] })).toBe(true);
			expect(collectRevisionRanges(view.state.doc)).toEqual([]);
		}
		const doc = await (
			await JSZip.loadAsync(await editor.saveBytes())
		)
			.file('word/document.xml')!
			.async('string');
		expect(doc).toContain(LATER);
	});

it('keeps a paragraph whose note a deleted note renumbers as it was, the deletion rejected', async () => {
	// 3017: deleting an earlier note reference with tracking rebuilt the later paragraphs unchanged;
	// read as edited, the one the editor does not hold exactly was written again after Reject All.
	const first =
		'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>';
	const body = `<w:p><w:r><w:t>First paragraph here.</w:t></w:r>${first}</w:p>${LATER}`;
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	document.body.append(editor);
	await editor.load(await file(body, true));
	const view = (editor as unknown as { view: EditorView }).view;
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.type.name === 'noteReference') at = pos;
		return at < 0;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at, at + 1)));
	view.dispatch(view.state.tr.deleteSelection());
	expect(collectRevisionRanges(view.state.doc).map(({ kind }) => kind)).toEqual(['delete']);
	view.dispatch(closeHistory(view.state.tr));
	expect(rejectAllChanges(view, { authors: ['Ann'] })).toBe(true);
	expect(collectRevisionRanges(view.state.doc)).toEqual([]);
	const doc = await (
		await JSZip.loadAsync(await editor.saveBytes())
	)
		.file('word/document.xml')!
		.async('string');
	expect(doc).toContain(LATER);
});
