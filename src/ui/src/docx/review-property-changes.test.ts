// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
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
