import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, loadDocx, saveDocx } from './index';
import { fieldHyperlink, isWordNavigableHref } from './hyperlink';
import { expectParagraph } from './test-support/access';

describe('isWordNavigableHref', () => {
	it('accepts the schemes Word follows: http, https, mailto, tel and ftp', () => {
		for (const href of [
			'http://a',
			'HTTPS://a',
			' mailto:x@y.z',
			'tel:+27215550100',
			'TEL:555',
			'ftp://files.example.com/a.txt',
		])
			expect(isWordNavigableHref(href)).toBe(true);
	});

	it('rejects script, disguised, local and unknown targets', () => {
		for (const href of [
			'javascript:alert(1)',
			'java\u0000script:alert(1)',
			'data:text/html,x',
			'file:///c:/x',
			'C:\\Reports\\q1.docx',
			'/relative',
			'sms:555',
			'',
			undefined,
			42,
		])
			expect(isWordNavigableHref(href)).toBe(false);
	});
});

describe('tel and ftp hyperlinks', () => {
	it('round-trip as external relationships', async () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p1',
				runs: [
					{ text: 'Call', link: { href: 'tel:+27215550100' } },
					{ text: ' or ' },
					{ text: 'download', link: { href: 'ftp://files.example.com/a.txt' } },
				],
			},
		];
		const bytes = await saveDocx(model);
		const rels =
			(await (
				await JSZip.loadAsync(bytes)
			)
				.file('word/_rels/document.xml.rels')
				?.async('string')) ?? '';
		expect(rels).toContain('Target="tel:+27215550100" TargetMode="External"');
		expect(rels).toContain('Target="ftp://files.example.com/a.txt" TargetMode="External"');
		const reopened = expectParagraph((await loadDocx(bytes)).model.blocks[0]);
		expect(reopened.runs.map((run) => run.link?.href)).toEqual([
			'tel:+27215550100',
			undefined,
			'ftp://files.example.com/a.txt',
		]);
	});
});

describe('fieldHyperlink', () => {
	it('reads the target, location and ScreenTip of a HYPERLINK field', () => {
		expect(fieldHyperlink(' HYPERLINK "https://a.test/x" ')).toEqual({ href: 'https://a.test/x' });
		expect(fieldHyperlink('HYPERLINK \\l "_Toc1" \\h')).toEqual({ anchor: '_Toc1' });
		expect(fieldHyperlink('HYPERLINK "https://a.test" \\l "part" \\o "Tip \\"quoted\\""')).toEqual({
			href: 'https://a.test',
			anchor: 'part',
			tooltip: 'Tip "quoted"',
		});
		expect(fieldHyperlink('HYPERLINK \\t "_blank" "mailto:a@b.c"')).toEqual({
			href: 'mailto:a@b.c',
		});
	});

	it('links a cross-reference made with \\h, and nothing else', () => {
		expect(fieldHyperlink(' REF _Ref12 \\h ')).toEqual({ anchor: '_Ref12' });
		expect(fieldHyperlink('PAGEREF _Toc9 \\h')).toEqual({ anchor: '_Toc9' });
		expect(fieldHyperlink('REF _Ref12')).toBeUndefined();
		expect(fieldHyperlink('PAGE')).toBeUndefined();
		expect(fieldHyperlink('HYPERLINK')).toBeUndefined();
	});
});

describe('hyperlinks whose relationship is missing', () => {
	it('keeps the hyperlink and its r:id when its paragraph is rebuilt', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
				'<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rId99" w:history="1"><w:r><w:t>the plan</w:t></w:r></w:hyperlink><w:r><w:t>.</w:t></w:r></w:p>' +
				'<w:sectPr/></w:body></w:document>',
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		expect(paragraph.runs[1]).toMatchObject({ link: { relationshipId: 'rId99' } });
		paragraph.runs[0]!.text = 'Read ';
		paragraph.runs[1]!.text = 'the whole plan';
		const saved = await loaded.save(loaded.model);
		const xml = (await (await JSZip.loadAsync(saved)).file('word/document.xml')?.async('string'))!;
		expect(xml).toMatch(
			/<w:hyperlink r:id="rId99"[^>]*><w:r><w:t>the whole plan<\/w:t><\/w:r><\/w:hyperlink>/,
		);
		expect(xml).toContain('Read ');
	});
});
