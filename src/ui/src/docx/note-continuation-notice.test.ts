// @vitest-environment jsdom
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx, type DocumentModel } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { docToModel, modelToDoc } from './model-adapter';
import { insertNote, nextNoteId } from './note-commands';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const special = (type: string, id: string, body: string) =>
	`<w:footnote w:type="${type}" w:id="${id}"><w:p>${body}</w:p></w:footnote>`;

/** A document whose footnotes part holds Word's three special stories, the notice as id 1. */
async function documentWithNotice(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}">${special('separator', '-1', '<w:r><w:separator/></w:r>')}${special('continuationSeparator', '0', '<w:r><w:continuationSeparator/></w:r>')}${special('continuationNotice', '1', '<w:r><w:t>Notice</w:t></w:r>')}</w:footnotes>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it('reserves the ids of the separator stories for new notes', () => {
	expect(nextNoteId([], ['-1', '0', '1'])).toBe('2');
	expect(nextNoteId([{ id: '3', blocks: [] }], ['1'])).toBe('4');
	expect(nextNoteId(undefined)).toBe('1');
});

it('inserts a footnote beside a continuation notice with id 1, saves and reopens both', async () => {
	const loaded = await loadDocx(await documentWithNotice());
	let model: DocumentModel = loaded.model;
	expect(model.footnotes ?? []).toEqual([]);
	expect(model.footnoteSeparators?.continuationNotice?.id).toBe('1');
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc: modelToDoc(model) }),
		dispatchTransaction(tr) {
			view.updateState(view.state.apply(tr));
			model = docToModel(view.state.doc, model);
		},
	});
	let id: string;
	try {
		({ id } = insertNote(view, model, 'footnote'));
	} finally {
		view.destroy();
	}
	expect(id).toBe('2');
	const bytes = await loaded.save(model);
	const reopened = (await loadDocx(bytes)).model;
	expect(reopened.footnotes?.map((note) => note.id)).toEqual(['2']);
	expect(reopened.footnoteSeparators?.continuationNotice?.id).toBe('1');
	const xml = await (await JSZip.loadAsync(bytes)).file('word/footnotes.xml')!.async('string');
	expect(xml).toMatch(/w:type="continuationNotice" w:id="1"><w:p><w:r><w:t>Notice<\/w:t>/);
	expect(xml.match(/w:id="1"/g)).toHaveLength(1);
});
