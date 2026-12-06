// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { loadDocx, listRevisions, type DocumentModel, type Table } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

const fixtures = join(process.cwd(), '../core/docx/__fixtures__/property-revisions');
async function fixture(name: string): Promise<DocumentModel> {
	return (await loadDocx(new Uint8Array(readFileSync(join(fixtures, `${name}.docx`))))).model;
}
function mount(model: DocumentModel): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}
const D = 'w:date="2026-12-06T10:00:00Z"';
/** Bold by one reviewer, an insertion by another and an insertion by the first. */
async function mixedChanges(): Promise<DocumentModel> {
	const bytes = await docx(
		`<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1" w:author="Ann" ${D}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">Bold </w:t></w:r>` +
			`<w:ins w:id="2" w:author="Ben" ${D}><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>` +
			`<w:ins w:id="3" w:author="Ann" ${D}><w:r><w:t>more</w:t></w:r></w:ins></w:p>`,
	);
	return (await loadDocx(bytes)).model;
}
function click(editor: DocxEditorElement, label: string): void {
	root(editor).querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!.click();
}
const root = (editor: DocxEditorElement) => editor.shadowRoot!;
function choose(editor: DocxEditorElement, label: string, value: string): void {
	const select = root(editor).querySelector<HTMLSelectElement>(`select[aria-label="${label}"]`)!;
	select.value = value;
	select.dispatchEvent(new Event('change', { bubbles: true }));
}

describe('Review markup: balloons, Show Markup and formatting-only resolution', () => {
	afterEach(() => document.body.replaceChildren());

	it('shows Word’s "Formatted:" balloon for a run formatting change in All Markup', async () => {
		const editor = mount(await mixedChanges());
		const balloon = root(editor).querySelector('.dve-format-balloon');
		expect(balloon?.textContent).toBe('Formatted: Font: Bold');
		choose(editor, 'Display for review', 'simple');
		expect(root(editor).querySelector('.dve-format-balloon')).toBeNull();
	});

	it('shows "Formatted Table" for a table property change', async () => {
		const editor = mount(await fixture('cell-shading'));
		expect(root(editor).querySelector('.dve-format-balloon')?.textContent).toBe('Formatted Table');
	});

	it('Show Markup > Formatting hides formatting marks and lists the reviewers', async () => {
		const editor = mount(await mixedChanges());
		const menu = root(editor).querySelector<HTMLSelectElement>('[data-review-markup-control]')!;
		expect([...menu.options].map((option) => option.value)).toEqual([
			'formatting',
			'all-reviewers',
			'author:Ann',
			'author:Ben',
		]);
		choose(editor, 'Show markup', 'formatting');
		expect(root(editor).querySelector('.dve-format-balloon')).toBeNull();
		expect(root(editor).querySelector('.dve-revision-format-markup')).toBeNull();
		expect(
			menu.querySelector<HTMLOptionElement>('option[value="formatting"]')?.dataset.checked,
		).toBe('false');
	});

	it('Accept all formatting resolves only the formatting changes', async () => {
		const editor = mount(await mixedChanges());
		const before = listRevisions(editor.documentModel!).map((entry) => entry.kind);
		expect(before).toContain('insert');
		expect(before).toContain('formatChange');
		choose(editor, 'Accept options', 'acceptFormatting');
		const after = listRevisions(editor.documentModel!).map((entry) => entry.kind);
		expect(after).toContain('insert');
		expect(after).not.toContain('formatChange');
	});

	it('Reject all changes shown leaves a hidden reviewer’s changes', async () => {
		const editor = mount(await mixedChanges());
		choose(editor, 'Show markup', 'author:Ann');
		expect(root(editor).querySelector('.dve-format-balloon')).toBeNull();
		choose(editor, 'Reject options', 'rejectShown');
		expect(listRevisions(editor.documentModel!).map((entry) => entry.author)).toEqual([
			'Ann',
			'Ann',
		]);
		expect(editor.documentModel!.blocks[0]).toMatchObject({ type: 'paragraph' });
		expect(JSON.stringify(editor.documentModel!.blocks[0])).not.toContain('added');
	});

	it('joins a paragraph whose mark is deleted to the next in No Markup, as Word does', async () => {
		const bytes = await docx(
			`<w:p><w:pPr><w:rPr><w:del w:id="4" w:author="Ann" ${D}/></w:rPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>` +
				'<w:p><w:r><w:t>Two</w:t></w:r></w:p><w:p><w:r><w:t>Three</w:t></w:r></w:p>',
		);
		const editor = mount((await loadDocx(bytes)).model);
		const paragraphs = () => [...root(editor).querySelectorAll('.ProseMirror > p')];
		expect(root(editor).querySelector('.dve-revision-pilcrow.dve-revision-delete')).not.toBeNull();
		expect(root(editor).querySelector('.dve-mark-merged')).toBeNull();
		choose(editor, 'Display for review', 'final');
		expect(paragraphs()[0]?.classList.contains('dve-mark-merged')).toBe(true);
		expect(paragraphs()[1]?.classList.contains('dve-mark-merged')).toBe(false);
		expect(root(editor).querySelector('.dve-revision-pilcrow')).toBeNull();
		choose(editor, 'Display for review', 'original');
		expect(root(editor).querySelector('.dve-mark-merged')).toBeNull();
	});

	describe('tracked cell insertions and deletions from other tools', () => {
		const cell = (text: string, props = '') =>
			`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
		async function cells(): Promise<DocumentModel> {
			const bytes = await docx(
				'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
					`<w:tr>${cell('A1')}${cell('B1', `<w:cellIns w:id="1" w:author="Ann" ${D}/>`)}</w:tr>` +
					`<w:tr>${cell('A2')}${cell('B2', `<w:cellDel w:id="2" w:author="Ann" ${D}/>`)}</w:tr>` +
					'</w:tbl><w:p/>',
			);
			return (await loadDocx(bytes)).model;
		}
		const cellTexts = (editor: DocxEditorElement) =>
			(editor.documentModel!.blocks[0] as Table).rows.map((row) =>
				row.map((item) => item.paragraphs[0]?.runs.map((run) => run.text).join('')),
			);

		it('marks the cells and balloons them as Word names them', async () => {
			const editor = mount(await cells());
			expect(root(editor).querySelector('td[data-cell-revision="cellInsert"]')).not.toBeNull();
			expect(root(editor).querySelector('td[data-cell-revision="cellDelete"]')).not.toBeNull();
			const balloons = [...root(editor).querySelectorAll('.dve-format-balloon')].map(
				(balloon) => balloon.textContent,
			);
			expect(balloons).toEqual(['Inserted Cells', 'Deleted Cells']);
		});

		it('Reject all removes the inserted cell and keeps the deleted one, and saves', async () => {
			const editor = mount(await cells());
			click(editor, 'Reject all');
			expect(cellTexts(editor)).toEqual([['A1'], ['A2', 'B2']]);
			expect(root(editor).querySelector('td[data-cell-revision]')).toBeNull();
			expect(listRevisions(editor.documentModel!)).toEqual([]);
			const reloaded = (await loadDocx(await editor.saveBytes())).model;
			expect(listRevisions(reloaded)).toEqual([]);
			expect((reloaded.blocks[0] as Table).rows.map((row) => row.length)).toEqual([1, 2]);
		});

		it('accepts one cell change at a time from the caret', async () => {
			const editor = mount(await cells());
			const view = (editor as unknown as { view: EditorView }).view;
			let caret = -1;
			view.state.doc.descendants((node, pos) => {
				if (node.isText && node.text === 'B2') caret = pos + 1;
			});
			view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, caret)));
			click(editor, 'Accept');
			expect(cellTexts(editor)).toEqual([['A1', 'B1'], ['A2']]);
			expect(listRevisions(editor.documentModel!).map((entry) => entry.kind)).toEqual([
				'cellInsert',
			]);
		});
	});
});
