// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import JSZip from 'jszip';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import { registerDocxEditor, type DocxEditorElement } from './index';
import { toggleFormat } from './toggle-commands';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;

/** `A «Value» B`, the middle word in a plain text control whose content is locked. */
async function mount() {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t xml:space="preserve">A </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="1"/><w:lock w:val="sdtContentLocked"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Value</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> B</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}

/** The editor range of the control's text `Value`. */
function value(editor: DocxEditorElement): { from: number; to: number } {
	let from = -1;
	viewOf(editor).state.doc.descendants((node, pos) => {
		if (from < 0 && node.isText && node.text === 'Value') from = pos;
		return from < 0;
	});
	return { from, to: from + 5 };
}

const valueRun = (editor: DocxEditorElement) =>
	(editor.documentModel!.blocks[0] as Paragraph).runs.find((run) => run.text === 'Value');

it('formats the text of a content-locked control only with contentLockAllowsFormatting', async () => {
	for (const allowed of [false, true]) {
		const editor = await mount();
		expect(editor.contentLockAllowsFormatting).toBe(false);
		editor.contentLockAllowsFormatting = allowed;
		const view = viewOf(editor);
		const { from, to } = value(editor);
		view.dispatch(view.state.tr.addMark(from, to, view.state.schema.marks.bold!.create()));
		expect(Boolean(valueRun(editor)?.bold)).toBe(allowed);
		expect(valueRun(editor)?.contentControl?.lock).toBe('sdtContentLocked');
		editor.remove();
	}
});

it('keeps refusing typing and deleting in a content-locked control with the option', async () => {
	const editor = await mount();
	editor.contentLockAllowsFormatting = true;
	const view = viewOf(editor);
	const { from, to } = value(editor);
	view.dispatch(view.state.tr.insertText('x', from + 2));
	view.dispatch(view.state.tr.delete(from + 1, to - 1));
	view.dispatch(view.state.tr.split(from + 2));
	expect(view.state.doc.textContent).toBe('A Value B');
	expect(view.state.doc.childCount).toBe(1);
});

const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (inner: string) => `<w:r>${inner}</w:r>`;
/** `Value { DATE }` and a footnote reference in a rich text control whose content is locked. */
const LOCKED_FIELD = `<w:p><w:sdt><w:sdtPr><w:id w:val="2"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${run('<w:t xml:space="preserve">Value </w:t>')}${run('<w:fldChar w:fldCharType="begin"/>')}${run('<w:instrText xml:space="preserve"> DATE </w:instrText>')}${run('<w:fldChar w:fldCharType="separate"/>')}${run('<w:t>1/2/2026</w:t>')}${run('<w:fldChar w:fldCharType="end"/>')}${run('<w:footnoteReference w:id="1"/>')}</w:sdtContent></w:sdt>${run('<w:t xml:space="preserve"> B</w:t>')}</w:p>`;

/** The control above in a package with its footnote; `tracked` turns Track Changes on. */
async function mountField(tracked = false) {
	const zip = new JSZip();
	const part = (name: string, type: string) =>
		`<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${part('document', 'document.main')}${part('footnotes', 'footnotes')}${part('settings', 'settings')}</Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId2" Type="${OFFICE}/footnotes" Target="footnotes.xml"/><Relationship Id="rId3" Type="${OFFICE}/settings" Target="settings.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${LOCKED_FIELD}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W}"><w:footnote w:id="1"><w:p>${run('<w:footnoteRef/>')}${run('<w:t xml:space="preserve"> Note 1.</w:t>')}</w:p></w:footnote></w:footnotes>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}">${tracked ? '<w:trackRevisions/>' : ''}</w:settings>`,
	);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'A';
	document.body.append(editor);
	await editor.load(await zip.generateAsync({ type: 'uint8array' }));
	return editor;
}

/** Selects the first paragraph and presses Bold. */
function boldParagraph(editor: DocxEditorElement): void {
	const view = viewOf(editor);
	const paragraph = view.state.doc.firstChild!;
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, paragraph.nodeSize - 1)),
	);
	toggleFormat('bold')(view.state, view.dispatch);
}

const controlRuns = (editor: DocxEditorElement) =>
	(editor.documentModel!.blocks[0] as Paragraph).runs.filter((run) => run.contentControl);

it('formats a field and a note reference in a content-locked control only under the option', async () => {
	for (const allowed of [false, true]) {
		const editor = await mountField();
		editor.contentLockAllowsFormatting = allowed;
		boldParagraph(editor);
		const runs = controlRuns(editor);
		expect(runs.some((run) => run.fieldChar)).toBe(true);
		expect(runs.some((run) => run.noteReference)).toBe(true);
		expect(runs.map((run) => Boolean(run.bold))).toEqual(runs.map(() => allowed));
		expect(viewOf(editor).state.doc.textContent).toContain('Value 1/2/2026');
		editor.remove();
	}
});

it('records the formatting of the field and the note reference as tracked, as for the text', async () => {
	const editor = await mountField(true);
	editor.contentLockAllowsFormatting = true;
	boldParagraph(editor);
	const runs = controlRuns(editor);
	expect(runs.map((run) => Boolean(run.bold))).toEqual(runs.map(() => true));
	expect(runs.map((run) => run.formatRevision?.kind ?? run.revision?.kind)).toEqual(
		runs.map(() => 'formatChange'),
	);
});

it('still refuses a field change that is not formatting under the option', async () => {
	const editor = await mountField();
	editor.contentLockAllowsFormatting = true;
	const view = viewOf(editor);
	const markers: { pos: number; node: ProseMirrorNode }[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker') markers.push({ pos, node });
	});
	const code = markers.find(({ node }) => node.attrs.code)!;
	const before = view.state.doc;
	view.dispatch(view.state.tr.setNodeAttribute(code.pos, 'code', ' TIME '));
	// Its control taken out of its run properties: not formatting either.
	const begin = markers.find(({ node }) => node.attrs.kind === 'begin')!;
	const format = JSON.parse(String(begin.node.attrs.format ?? '{}')) as Record<string, unknown>;
	delete format.contentControl;
	view.dispatch(view.state.tr.setNodeAttribute(begin.pos, 'format', JSON.stringify(format)));
	// A revision record that is not a formatting change is not formatting either.
	const inserted = {
		...JSON.parse(String(begin.node.attrs.format ?? '{}')),
		revision: { kind: 'insertion', id: '1', author: 'A' },
	};
	view.dispatch(view.state.tr.setNodeAttribute(begin.pos, 'format', JSON.stringify(inserted)));
	expect(view.state.doc.eq(before)).toBe(true);
});
