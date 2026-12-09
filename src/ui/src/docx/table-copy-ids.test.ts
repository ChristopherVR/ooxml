// @vitest-environment jsdom
import JSZip from 'jszip';
import { loadDocx, type Table } from 'ooxml-core/docx';
import { Fragment, Slice } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

const cell = (text: string, merge = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/>${merge}</w:tcPr><w:p>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p></w:tc>`;
const grid =
	'<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/></w:tblGrid>';
const tables = {
	simple: `<w:tbl>${grid}<w:tr>${cell('A1')}${cell('A2')}</w:tr><w:tr>${cell('B1')}${cell('B2')}</w:tr></w:tbl>`,
	merged: `<w:tbl>${grid}<w:tr>${cell('A1', '<w:vMerge w:val="restart"/>')}${cell('A2')}</w:tr><w:tr>${cell('', '<w:vMerge/>')}${cell('B2')}</w:tr></w:tbl>`,
};

async function mount(table: string): Promise<DocxEditorElement> {
	const body = `<w:p><w:r><w:t>Before</w:t></w:r></w:p>${table}<w:p><w:r><w:t>After</w:t></w:r></w:p>`;
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = (await loadDocx(await docx(body))).model;
	document.body.append(editor);
	return editor;
}
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const tablesOf = (editor: DocxEditorElement) =>
	editor.documentModel!.blocks.filter((block): block is Table => block.type === 'table');
const paragraphIds = (table: Table) =>
	table.rows.flat().flatMap((c) => c.paragraphs.map((p) => p.id));

/** Ctrl+drag drops the dragged table node itself, attributes and ids included, as a copy. */
function dropCopy(editor: DocxEditorElement, where: 'start' | 'end'): void {
	const view = viewOf(editor);
	let at = -1;
	view.state.doc.forEach((node, pos) => {
		if (node.type.name === 'table') at = pos;
	});
	const to = where === 'start' ? 0 : view.state.doc.content.size;
	const slice = new Slice(Fragment.from(view.state.doc.nodeAt(at)!), 0, 0);
	view.dispatch(view.state.tr.replace(to, to, slice).setMeta('uiEvent', 'drop'));
}

describe('a table copied by Ctrl+drag', () => {
	afterEach(() => document.body.replaceChildren());

	for (const [kind, table] of Object.entries(tables))
		for (const where of ['start', 'end'] as const)
			it(`saves a ${kind} table copied to the ${where}, the original keeping its ids`, async () => {
				const editor = await mount(table);
				const [original] = tablesOf(editor);
				dropCopy(editor, where);
				const after = tablesOf(editor);
				expect(after).toHaveLength(2);
				const kept = where === 'start' ? after[1]! : after[0]!;
				const copy = where === 'start' ? after[0]! : after[1]!;
				expect(kept.id).toBe(original!.id);
				expect(paragraphIds(kept)).toEqual(paragraphIds(original!));
				expect(copy.id).not.toBe(original!.id);
				expect(paragraphIds(copy).some((id) => paragraphIds(original!).includes(id))).toBe(false);
				const zip = await JSZip.loadAsync(await editor.saveBytes());
				const xml = await zip.file('word/document.xml')!.async('string');
				expect(xml.match(/<w:tbl>/g)).toHaveLength(2);
				expect(xml.match(/<w:t>A1<\/w:t>/g)).toHaveLength(2);
			});
});
