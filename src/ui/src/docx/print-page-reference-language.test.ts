// @vitest-environment jsdom
import JSZip from 'jszip';
import { afterEach, expect, it } from 'vitest';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

it('uses the current editor language for relative page references in Print Layout', async () => {
	const zip = new JSZip();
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

it.each([
	['PAGEREF Target', 'v'],
	['PAGEREF Target \\p', 'en la página v'],
])(
	'resolves %s in repeating headers and footers without changing locked fields',
	async (instr, label) => {
		const zip = new JSZip();
		const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body>` +
				'<w:p><w:r><w:t>First page</w:t></w:r>' +
				'<w:fldSimple w:instr="PAGEREF Heading \\p"><w:r><w:t>stale</w:t></w:r></w:fldSimple></w:p>' +
				'<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="1" w:name="Target"/>' +
				'<w:r><w:t>Second page</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
				'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>' +
				'<w:pgNumType w:start="4" w:fmt="lowerRoman"/></w:sectPr></w:body></w:document>',
		);
		zip.file(
			'word/_rels/document.xml.rels',
			'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
				`<Relationship Id="rId1" Type="${r}/header" Target="header1.xml"/>` +
				`<Relationship Id="rId2" Type="${r}/footer" Target="footer1.xml"/></Relationships>`,
		);
		const field = (text: string, locked = false) =>
			`<w:fldSimple w:instr="${instr}"${locked ? ' w:fldLock="true"' : ''}><w:r><w:t>${text}</w:t></w:r></w:fldSimple>`;
		zip.file(
			'word/header1.xml',
			`<w:hdr xmlns:w="${w}"><w:p><w:bookmarkStart w:name="Heading" w:id="2"/>${field('cached')}<w:bookmarkEnd w:id="2"/></w:p></w:hdr>`,
		);
		zip.file(
			'word/footer1.xml',
			`<w:ftr xmlns:w="${w}"><w:p>${field('cached')}</w:p><w:p>${field('locked', true)}</w:p>` +
				'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGEREF Heading \\p</w:instrText></w:r>' +
				'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>',
		);
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.surfaceOnly = true;
		editor.locale = 'es-MX';
		document.body.append(editor);
		await editor.load(await zip.generateAsync({ type: 'uint8array' }));
		expect(editor.getNavigationProps().onViewModeChange('print')).toBe(true);
		const pages = [...editor.shadowRoot!.querySelectorAll('.dve-print-page')];
		expect(pages).toHaveLength(2);
		expect(pages[0]?.textContent).toContain('en la página i');
		for (const page of pages) {
			expect(page.querySelector('.dve-print-header')?.textContent).toBe(label);
			expect(page.querySelector('.dve-print-footer')?.textContent).toBe(label + 'lockedpor encima');
		}
	},
);
