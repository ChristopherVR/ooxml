// Small documents with tables for the table editing tests, and what the editor and the file hold of them.
import JSZip from 'jszip';
import type { EditorView } from 'prosemirror-view';
import type { Node } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { loadDocx, type Block, type DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from '../editor-core';
import type { DocxEditorElement } from '../index';
import { packageOf } from './picture-stories';

export const p = (text = '', props = '') =>
	`<w:p>${props && `<w:pPr>${props}</w:pPr>`}${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
export const tc = (content: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
export const SECTION = '<w:sectPr/>';
export const START = '<w:vMerge w:val="restart"/>';
export const NEXT = '<w:vMerge/>';
/** A fixed table of two columns. */
export const tbl = (...rows: string[]) =>
	`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
/** Two rows of two cells. */
export const FOUR = tbl(tc(p('A')) + tc(p('B')), tc(p('C')) + tc(p('D')));

export async function openBody(body: string, track = false, story?: 'header' | 'footnote') {
	const rel = (type: string, target: string) =>
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
	const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
	const bytes = await packageOf({
		body:
			story === 'header'
				? `${p('Body')}<w:sectPr><w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rId1"/></w:sectPr>`
				: story
					? `<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`
					: body,
		bodyRels:
			story === 'header'
				? rel('header', 'header1.xml')
				: story
					? rel('footnotes', 'footnotes.xml')
					: '',
		...(story && {
			parts:
				story === 'header'
					? { 'word/header1.xml': `<w:hdr ${ns}>${body}</w:hdr>` }
					: {
							'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r></w:p>${body}</w:footnote></w:footnotes>`,
						},
		}),
	});
	const { model } = await loadDocx(bytes);
	model.trackChanges = track;
	const element = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(element);
	await element.load(bytes);
	const { core } = element as unknown as { core: EditorCore };
	if (track) core.view!.dispatch(core.view!.state.tr.setDocAttribute('trackChanges', true));
	if (story) {
		const shown = element.shadowRoot!.querySelector<HTMLElement>(
			story === 'header'
				? '.dve-header-footer-slot[data-slot="default"]'
				: '.dve-notes-footnote [data-docx-note-id="1"]',
		)!;
		shown.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
	}
	const view = core.targetView()!;
	const save = async () => (await loadDocx(await element.saveBytes())).model;
	const xml = async (part = 'word/document.xml') =>
		(await JSZip.loadAsync(await element.saveBytes())).file(part)!.async('string');
	return { element, core, view, save, xml };
}

/** Where `text` starts, or ends. */
export function at(view: EditorView, text: string, end = false): number {
	let found = -1;
	view.state.doc.descendants((node, pos) => {
		if (found < 0 && node.text?.includes(text))
			found = pos + node.text.indexOf(text) + (end ? text.length : 0);
	});
	return found;
}
export function select(view: EditorView, from: number, to = from): void {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
}
export function firstTable(doc: Node): { table: Node; tablePos: number; nested: boolean } {
	let found: { table: Node; tablePos: number; nested: boolean } | undefined;
	doc.descendants((table, tablePos) => {
		if (table.type.name === 'table') found ??= { table, tablePos, nested: false };
		return !found;
	});
	return found!;
}

const textOf = (blocks: readonly Block[]) =>
	blocks
		.map((block) => ('runs' in block ? block.runs.map(({ text }) => text).join('') : '#'))
		.join('/');
/** The blocks as text: a table as its rows, with `^` and `|` for merges and `+` for an inserted row. */
export const shown = ({ blocks }: Pick<DocumentModel, 'blocks'>): (string | string[])[] =>
	blocks.map((block) =>
		block.type === 'table'
			? block.rows.map(
					(row, index) =>
						(block.rowProperties?.[index]?.revision ? '+' : '') +
						row
							.map(
								(cell) =>
									textOf(cell.paragraphs) +
									(cell.verticalMerge ? (cell.verticalMerge === 'restart' ? '^' : '|') : ''),
							)
							.join(' '),
				)
			: textOf([block]) + ('markRevision' in block && block.markRevision ? '+' : ''),
	);
