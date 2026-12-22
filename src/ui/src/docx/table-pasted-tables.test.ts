// @vitest-environment jsdom
// A table put in a cell of a table the document already had (a building block's, a pasted one)
// through the conversion to the model and the save: plain, merged and already nested cells.
import JSZip from 'jszip';
import {
	createDocument,
	loadDocx,
	type Block,
	type DocumentModel,
	type Table,
	type TableCell,
} from 'ooxml-core/docx';
import { CONTROL_EDIT_META, RESTRUCTURE_TABLE_META } from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import { TextSelection } from 'prosemirror-state';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor } from './index';
import { docToModel, modelToDoc } from './model-adapter';
import { readBytes } from './picture-commands';
import { executeRestructure, type RestructureCommand } from './table-restructure-commands';

registerDocxEditor();

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (content: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
const grid =
	'<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/></w:tblGrid>';
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const inner = `<w:tbl>${grid}${row(cell(p('N1'), '<w:noWrap/>'), cell(p('N2')))}</w:tbl>`;
const controlled = (content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="6"/><w:docPartList><w:docPartGallery w:val="Quick Parts"/></w:docPartList></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const last = row(cell(p('B1')), cell(p('B2')));
const TABLES = {
	plain: `<w:tbl>${grid}${row(cell(p('A1')), cell(p('A2')))}${last}</w:tbl>`,
	controlled: `<w:tbl>${grid}${row(controlled(cell(p('A1'), '<w:cnfStyle w:val="100000000000"/>')), cell(p('A2')))}${last}</w:tbl>`,
	merged: `<w:tbl>${grid}${row(cell(p('A1')), cell(p('A2'), '<w:vMerge w:val="restart"/>'))}${row(cell(p('B1')), cell('<w:p/>', '<w:vMerge/>'))}</w:tbl>`,
	nested: `<w:tbl>${grid}${row(cell(p('A0') + inner + p('A1')), cell(p('A2')))}${last}</w:tbl>`,
};
type Kind = keyof typeof TABLES;

const text = (list: readonly Block[]): unknown[] =>
	list.map((block) =>
		block.type === 'paragraph'
			? block.runs.map((run) => run.text).join('')
			: block.rows.map((cells) => cells.map((item) => text(item.sourceBlocks ?? item.paragraphs))),
	);
const NEW: Table = {
	type: 'table',
	id: 'new',
	rows: [
		[
			{
				gridSpan: 2,
				paragraphs: [{ type: 'paragraph', id: 'new-1', runs: [{ text: 'NEW' }] }],
			} as TableCell,
		],
		[
			{ paragraphs: [{ type: 'paragraph', id: 'new-2', runs: [{ text: 'x' }] }] },
			{ paragraphs: [{ type: 'paragraph', id: 'new-3', runs: [{ text: 'y' }] }] },
		],
	],
	structureEditable: false,
	restructurable: true,
};
const NEW_TEXT = [[['NEW']], [['x'], ['y']]];

async function open(kind: Kind) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await docx(p('Before') + TABLES[kind] + p('After')));
	const view = (editor as unknown as { view: EditorView }).view;
	const loaded = editor.documentModel as DocumentModel;
	return { editor, view, loaded };
}
function find(view: EditorView, content: string): number {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.isText && node.text === content) at = pos;
	});
	return at;
}
/** Puts the paragraph `lead` and the table before the paragraph `anchor`, in its cell. */
function paste(view: EditorView, anchor: string) {
	const at = find(view, anchor) - 1;
	const lead: Block = { type: 'paragraph', id: 'lead', runs: [{ text: 'lead' }] };
	const { content } = modelToDoc({ ...createDocument(), blocks: [lead, NEW] });
	view.dispatch(
		view.state.tr
			.insert(at, content)
			.setMeta(CONTROL_EDIT_META, true)
			.setMeta(RESTRUCTURE_TABLE_META, true),
	);
}
let serial = 0;
function restructure(view: EditorView, at: string, command: RestructureCommand) {
	const { tr, doc } = view.state;
	view.dispatch(tr.setSelection(TextSelection.create(doc, find(view, at))));
	const done = executeRestructure(view, command, () => `made-${++serial}`, { rows: 1, columns: 2 });
	expect(done).toBe(true);
}
const cellText = (model: DocumentModel, index = 0) => {
	const table = model.blocks[1] as Table;
	return text(table.rows[0]![index]!.sourceBlocks ?? table.rows[0]![index]!.paragraphs);
};
async function reload(editor: DocxEditorElement) {
	return (await loadDocx(await readBytes(await editor.save()))).model;
}

describe('a table put in a cell', () => {
	afterEach(() => document.body.replaceChildren());

	const expected = {
		plain: ['lead', NEW_TEXT, 'A1'],
		controlled: ['lead', NEW_TEXT, 'A1'],
		merged: ['lead', NEW_TEXT, 'A2'],
		nested: ['A0', [[['N1'], ['N2']]], 'lead', NEW_TEXT, 'A1'],
	};
	const at = { plain: 'A1', controlled: 'A1', merged: 'A2', nested: 'A1' };
	const column = (kind: Kind) => (kind === 'merged' ? 1 : 0);

	for (const kind of Object.keys(TABLES) as Kind[]) {
		it(`is in the model and the saved file, in a ${kind} table`, async () => {
			const { editor, view, loaded } = await open(kind);
			paste(view, at[kind]);
			expect(cellText(docToModel(view.state.doc, loaded), column(kind))).toEqual(expected[kind]);
			const saved = await reload(editor);
			expect(cellText(saved, column(kind))).toEqual(expected[kind]);
			const made = (saved.blocks[1] as Table).rows[0]![column(kind)]!.sourceBlocks!.filter(
				(block): block is Table => block.type === 'table',
			).at(-1)!;
			expect(made.rows[0]![0]!.gridSpan).toBe(2);
			const [first] = (saved.blocks[1] as Table).rows[0]!;
			if (kind === 'controlled') {
				expect(first!.contentControl?.kind).toBe('docPartList');
				// A property of the cell that the model does not hold.
				const zip = await JSZip.loadAsync(await readBytes(await editor.save()));
				expect(await zip.file('word/document.xml')!.async('string')).toContain('cnfStyle');
			}
			// The table that was there keeps what the editor does not show.
			if (kind === 'nested')
				expect((first!.sourceBlocks![1] as Table).rows[0]![0]!.noWrap).toBe(true);
		});

		it(`stays when a row is then added to the ${kind} table`, async () => {
			const { editor, view, loaded } = await open(kind);
			paste(view, at[kind]);
			restructure(view, 'B1', 'rowAfter');
			const model = docToModel(view.state.doc, loaded);
			expect(cellText(model, column(kind))).toEqual(expected[kind]);
			const saved = await reload(editor);
			expect((saved.blocks[1] as Table).rows).toHaveLength(3);
			expect(cellText(saved, column(kind))).toEqual(expected[kind]);
		});

		it(`goes in a cell of the ${kind} table that was split`, async () => {
			const { editor, view, loaded } = await open(kind);
			restructure(view, 'B1', 'splitCell');
			paste(view, at[kind]);
			const model = docToModel(view.state.doc, loaded);
			expect(cellText(model, column(kind))).toEqual(expected[kind]);
			const saved = await reload(editor);
			expect(cellText(saved, column(kind))).toEqual(expected[kind]);
		});
	}

	it('goes in its own control beside a paragraph that is in one', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		const held = `<w:sdt><w:sdtPr><w:id w:val="8"/><w:alias w:val="Held"/></w:sdtPr><w:sdtContent>${p('A1')}</w:sdtContent></w:sdt>`;
		const body = `<w:tbl>${grid}${row(cell(held + p('A3')), cell(p('A2')))}${last}</w:tbl>`;
		await editor.load(await docx(p('Before') + body + p('After')));
		const { view } = editor as unknown as { view: EditorView };
		const contentControl = {
			id: '9',
			level: 'block' as const,
			kind: 'richText' as const,
			alias: 'New',
		};
		const { content } = modelToDoc({
			...createDocument(),
			blocks: [{ ...NEW, contentControl, outerContentControls: [] }],
		});
		view.dispatch(
			view.state.tr
				.insert(find(view, 'A3') - 1, content)
				.setMeta(CONTROL_EDIT_META, true)
				.setMeta(RESTRUCTURE_TABLE_META, true),
		);
		const saved = await reload(editor);
		expect(cellText(saved)).toEqual(['A1', NEW_TEXT, 'A3']);
		const blocks = (saved.blocks[1] as Table).rows[0]![0]!.sourceBlocks!;
		expect(blocks.map((block) => block.contentControl?.alias)).toEqual(['Held', 'New', undefined]);
	});

	it('goes from the model and the file when it is deleted again', async () => {
		const { editor, view, loaded } = await open('nested');
		let from = -1;
		view.state.doc.descendants((node, pos, parent) => {
			if (node.type.name === 'table' && parent?.type.name === 'tableCell') from = pos;
		});
		const size = view.state.doc.nodeAt(from)!.nodeSize;
		view.dispatch(view.state.tr.delete(from, from + size).setMeta(RESTRUCTURE_TABLE_META, true));
		expect(cellText(docToModel(view.state.doc, loaded))).toEqual(['A0', 'A1']);
		expect(cellText(await reload(editor))).toEqual(['A0', 'A1']);
	});
});
