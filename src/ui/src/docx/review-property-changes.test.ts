// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { listRevisions, loadDocx, type DocumentModel, type Table } from 'ooxml-core/docx';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

// Word 16 saved these with Track Changes on (src/core/docx/__fixtures__/property-revisions).
const fixture = async (name: string) =>
	(
		await loadDocx(
			new Uint8Array(
				readFileSync(
					join(process.cwd(), `../core/docx/__fixtures__/property-revisions/${name}.docx`),
				),
			),
		)
	).model;

function mount(model: DocumentModel): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}
const click = (editor: DocxEditorElement, label: string) =>
	editor.shadowRoot?.querySelector<HTMLButtonElement>(`[aria-label="${label}"]`)?.click();
const table = (editor: DocxEditorElement) =>
	editor.documentModel!.blocks.find((block): block is Table => block.type === 'table')!;

describe('tracked table and section property changes in the editor', () => {
	afterEach(() => document.body.replaceChildren());

	it('Reject all restores a cell shading Word recorded as Formatted Table', async () => {
		const editor = mount(await fixture('cell-shading'));
		expect(table(editor).rows[0]?.[0]?.shadingFill).toBe('#FFFF00');
		click(editor, 'Reject all');
		expect(table(editor).rows[0]?.[0]?.shadingFill).toBeUndefined();
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});

	it('Accept all keeps the row height and drops the change', async () => {
		const editor = mount(await fixture('row-height'));
		const height = table(editor).rowProperties?.[1]?.heightTwips;
		expect(height).toBeGreaterThan(0);
		click(editor, 'Accept all');
		expect(table(editor).rowProperties?.[1]?.heightTwips).toBe(height);
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});

	it('Reject all restores the section margins', async () => {
		const editor = mount(await fixture('section-margins'));
		const before = editor.documentModel!.sections?.at(-1)?.marginTopTwips;
		click(editor, 'Reject all');
		const section = editor.documentModel!.sections?.at(-1);
		expect(section?.marginTopTwips).not.toBe(before);
		expect(section?.formatRevision).toBeUndefined();
	});
});

describe('recording table formatting while tracking', () => {
	afterEach(() => document.body.replaceChildren());

	const view = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
	function tablePos(editor: DocxEditorElement): number {
		let found = -1;
		view(editor).state.doc.forEach((node, offset) => {
			if (found < 0 && node.type.name === 'table') found = offset;
		});
		return found;
	}
	async function tracked(): Promise<DocxEditorElement> {
		const model = await fixture('cell-shading-accepted');
		model.trackChanges = true;
		return mount(model);
	}
	/** Sets the first cell's height-free shading the way the Table tab does: node attributes. */
	function shadeFirstCell(editor: DocxEditorElement, fill: string) {
		const pm = view(editor);
		const cellPos = tablePos(editor) + 2;
		pm.dispatch(
			pm.state.tr
				.setNodeAttribute(cellPos, 'shadingFill', fill)
				.setNodeAttribute(cellPos, 'directShadingFill', fill)
				.setNodeAttribute(cellPos, 'shadingEdited', true),
		);
	}

	it('records one Formatted Table change that keeps the first snapshot', () => {
		return tracked().then(async (editor) => {
			shadeFirstCell(editor, '#00FF00');
			shadeFirstCell(editor, '#0000FF');
			const entries = listRevisions(editor.documentModel!);
			expect(entries.map((entry) => entry.kind)).toEqual(['tableChange']);
			expect(table(editor).rows[0]?.[0]?.formatRevision?.previousProperties).toMatchObject({
				shadingFill: '#FFFF00',
			});
			const bytes = await editor.saveBytes();
			const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
			if (!/<w:tcPrChange [^>]*w:author="[^"]*"[^>]*>s*<w:tcPr>.*w:fill="FFFF00"/s.test(xml))
				throw new Error(xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('<w:tbl>') + 3000));
			expect(xml).toMatch(/<w:tcPrChange [^>]*w:author="[^"]*"[^>]*>\s*<w:tcPr>.*w:fill="FFFF00"/s);
			expect(xml).toContain('<w:tblPrChange');
			const reloaded = (await loadDocx(bytes)).model;
			expect(listRevisions(reloaded).map((entry) => entry.kind)).toEqual(['tableChange']);
		});
	});

	it('rejects the recorded change back to the first snapshot', async () => {
		const editor = await tracked();
		shadeFirstCell(editor, '#00FF00');
		expect(editor.shadowRoot?.querySelector('table.dve-revision-table')).not.toBeNull();
		click(editor, 'Reject all');
		expect(table(editor).rows[0]?.[0]?.shadingFill).toBe('#FFFF00');
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});

	it('drops the change when the formatting is put back', async () => {
		const editor = await tracked();
		shadeFirstCell(editor, '#00FF00');
		shadeFirstCell(editor, '#FFFF00');
		expect(listRevisions(editor.documentModel!)).toEqual([]);
	});
});
