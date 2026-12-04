import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { expectParagraph } from './test-support/access';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function fixture(bodyXml: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const textOf = async (bodyXml: string): Promise<string> => {
	const loaded = await loadDocx(await fixture(bodyXml));
	return expectParagraph(loaded.model.blocks[0])
		.runs.map((run) => ('text' in run ? run.text : ''))
		.join('');
};

describe('raw whitespace inside w:t', () => {
	it('reads a raw line feed as one space, as Word draws it', async () => {
		expect(
			await textOf('<w:p><w:r><w:t xml:space="preserve">first\nsecond</w:t></w:r></w:p>'),
		).toBe('first second');
		expect(await textOf('<w:p><w:r><w:t>first\nsecond</w:t></w:r></w:p>')).toBe('first second');
	});

	it('reads a carriage return and line feed pair as a single space, a lone one as a space', async () => {
		expect(await textOf('<w:p><w:r><w:t>first&#13;&#10;second</w:t></w:r></w:p>')).toBe(
			'first second',
		);
		expect(await textOf('<w:p><w:r><w:t>first&#13;second</w:t></w:r></w:p>')).toBe('first second');
	});

	it('keeps one space per raw line feed', async () => {
		expect(
			await textOf('<w:p><w:r><w:t xml:space="preserve">first\n\nsecond</w:t></w:r></w:p>'),
		).toBe('first  second');
	});

	it('reads a raw tab character as a space, not a tab stop', async () => {
		expect(
			await textOf('<w:p><w:r><w:t xml:space="preserve">first\tsecond</w:t></w:r></w:p>'),
		).toBe('first second');
	});

	it('still reads break and tab elements as a line break and a tab', async () => {
		expect(
			await textOf(
				'<w:p><w:r><w:t>first</w:t><w:br/><w:t>second</w:t><w:tab/><w:t>third</w:t></w:r></w:p>',
			),
		).toBe('first\nsecond\tthird');
	});

	it('reads deleted text the same way', async () => {
		const loaded = await loadDocx(
			await fixture(
				'<w:p><w:del w:id="1" w:author="A" w:date="2024-01-01T00:00:00Z"><w:r><w:delText>gone\ntoo</w:delText></w:r></w:del></w:p>',
			),
		);
		expect(JSON.stringify(loaded.model.blocks[0])).toContain('gone too');
	});

	it('leaves the source bytes untouched on a save without edits', async () => {
		const bytes = await fixture(
			'<w:p><w:r><w:t xml:space="preserve">first\nsecond</w:t></w:r></w:p>',
		);
		const loaded = await loadDocx(bytes);
		expect(await loaded.save()).toEqual(bytes);
	});
});
