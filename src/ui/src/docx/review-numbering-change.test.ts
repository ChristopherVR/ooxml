// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { listRevisions, loadDocx } from 'ooxml-core/docx';
import { afterEach, describe, expect, it } from 'vitest';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

// Saved with a legacy list-number change (`w:numPr/w:numberingChange`), which Word 16 lists as
// "Formatted Bullets and Numbering" and removes on Accept or Reject.
const FIXTURE = join(
	__dirname,
	'../../../core/docx/__fixtures__/numbering-revisions/legacy-numbering-change.docx',
);

async function mount(): Promise<DocxEditorElement> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(FIXTURE)));
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}
const balloons = (editor: DocxEditorElement) =>
	[...editor.shadowRoot!.querySelectorAll('.dve-format-balloon')].map((node) => node.textContent);

describe('legacy list-number changes in the editor', () => {
	afterEach(() => document.body.replaceChildren());

	for (const label of ['Accept all', 'Reject all'])
		it(`shows Word's balloon and ${label.toLowerCase()} removes the change`, async () => {
			const editor = await mount();
			expect(balloons(editor)).toEqual(['Formatted Bullets and Numbering']);
			editor.shadowRoot!.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!.click();
			expect(balloons(editor)).toEqual([]);
			expect(listRevisions(editor.documentModel!)).toEqual([]);
			const zip = await JSZip.loadAsync(await editor.saveBytes());
			const xml = await zip.file('word/document.xml')!.async('string');
			expect(xml).not.toContain('numberingChange');
			expect(xml.match(/<w:numId w:val="1"\/>/g)).toHaveLength(4);
		});
});

describe('list numbering changed while tracking', () => {
	afterEach(() => document.body.replaceChildren());

	it('records a paragraph-property change with the prior w:numPr, as Word 16 does', async () => {
		const editor = await mount();
		editor.shadowRoot!.querySelector<HTMLButtonElement>('button[aria-label="Accept all"]')!.click();
		editor.documentModel = { ...editor.documentModel!, trackChanges: true };
		await Promise.resolve();
		editor
			.shadowRoot!.querySelector<HTMLButtonElement>('button[aria-label="Bulleted list"]')!
			.click();
		const [balloon] = balloons(editor);
		expect(balloon).toMatch(/^Formatted: .*Bulleted \+ Level: 1/);
		const xml = await (
			await JSZip.loadAsync(await editor.saveBytes())
		)
			.file('word/document.xml')!
			.async('string');
		// Word keeps the earlier list in w:pPrChange/w:pPr/w:numPr (`numbering-revisions/to-bullets`).
		expect(xml).toMatch(
			/<w:pPrChange [^>]*>\s*<w:pPr>.*?<w:numId w:val="1"\/>.*?<\/w:pPr>\s*<\/w:pPrChange>/,
		);
	});
});
