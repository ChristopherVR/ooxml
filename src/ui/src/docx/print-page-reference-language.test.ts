// @vitest-environment jsdom
import JSZip from 'jszip';
import { afterEach, expect, it } from 'vitest';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

it('uses the current editor language for relative page references in Print Layout', async () => {
	const zip = new JSZip();
	const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>` +
			'<w:p><w:bookmarkStart w:id="1" w:name="Target"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
			'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGEREF Target \\p</w:instrText></w:r>' +
			'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>cached</w:t></w:r>' +
			'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:sectPr/></w:body></w:document>',
	);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.surfaceOnly = true;
	document.body.append(editor);
	await editor.load(await zip.generateAsync({ type: 'uint8array' }));
	expect(editor.getNavigationProps().onViewModeChange('print')).toBe(true);
	const text = () => editor.shadowRoot!.querySelector('.dve-print-page')?.textContent;
	expect(text()).toContain('above');
	editor.locale = 'es-MX';
	await expect.poll(text).toContain('por encima');
	editor.locale = 'de-DE';
	await expect.poll(text).toContain('above');
});
