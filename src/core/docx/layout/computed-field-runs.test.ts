import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { drawn } from '../test-support/computed-fields';

const fixture = (name: string) =>
	readFile(new URL(`../__fixtures__/computed-fields/${name}.docx`, import.meta.url));

describe('computed field runs', () => {
	it('hides SET results while preserving the assignment and displaying REF results', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
			<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SET Value 99 </w:instrText></w:r>
			<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>99</w:t></w:r>
			<w:r><w:fldChar w:fldCharType="end"/></w:r>
			<w:fldSimple w:instr=" set Other 7 "><w:r><w:t>7</w:t></w:r></w:fldSimple>
			<w:fldSimple w:instr=" REF Value "><w:r><w:t>Value: 99</w:t></w:r></w:fldSimple>
			</w:p></w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const loaded = await loadDocx(bytes);
		expect(drawn(loaded.model).map((p) => p.text)).toEqual(['Value: 99']);
		expect(await loaded.save()).toEqual(bytes);
	});

	it('draws DOCPROPERTY results from the properties, keeping source lengths', async () => {
		const { model } = await loadDocx(await fixture('doc-property'));
		const before = drawn(model);
		const after = drawn({ ...model, properties: { ...model.properties, title: 'Edited' } });
		expect(before[0]?.text).toBe('my report title');
		expect(after[0]).toEqual({ text: 'Edited', length: before[0]!.length });
		expect(after[1]?.text).toBe('EDITED');
		const others = (items: typeof before) =>
			items
				.filter((_, index) => !/report title/i.test(before[index]!.text))
				.map((item) => item.text);
		expect(others(after)).toEqual(others(before));
	});
});
