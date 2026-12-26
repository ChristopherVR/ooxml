import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { computeListLabels, computeListNumbering } from './numbering-format';
import { loadDocx } from './parse';
import { drawn } from './test-support/computed-fields';

// Word 16 inserted and updated these fields (`__fixtures__/computed-fields/`); it saves them
// without results, so what it shows was read from its PDF export into native-reference.json.
const folder = new URL('./__fixtures__/computed-fields/', import.meta.url);
const reference = JSON.parse(await readFile(new URL('native-reference.json', folder), 'utf8')) as {
	documents: Record<string, string[]>;
};

const normal = (text: string) => text.replace(/\s+/g, ' ').trim();

describe('LISTNUM', () => {
	it.each(Object.keys(reference.documents).filter((name) => name.startsWith('list-number')))(
		'draws %s as Word does',
		async (name) => {
			const { model } = await loadDocx(await readFile(new URL(`${name}.docx`, folder)));
			expect(
				drawn(model)
					.map((item) => normal(item.text))
					.filter(Boolean),
			).toEqual(reference.documents[name]);
		},
	);

	it('moves the list of its paragraph on, so later list labels count it', async () => {
		const { model } = await loadDocx(await readFile(new URL('list-number-1.docx', folder)));
		const labels = computeListLabels(model);
		const shown = model.blocks.flatMap((block) => labels.get(block.id)?.text ?? []);
		expect(shown).toEqual(['1.', '4.', '6.']);
	});

	it('resolves a custom list template by its w:name, sharing its counter, and counts an unknown name as NumberDefault', async () => {
		const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
		const zip = new JSZip();
		zip.file(
			'[Content_Types].xml',
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
				'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
				'<Default Extension="xml" ContentType="application/xml"/>' +
				'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
				'<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' +
				'</Types>',
		);
		zip.file(
			'_rels/.rels',
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
				'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
				'</Relationships>',
		);
		zip.file(
			'word/_rels/document.xml.rels',
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
				'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
				'</Relationships>',
		);
		zip.file(
			'word/numbering.xml',
			`<?xml version="1.0" encoding="UTF-8"?><w:numbering ${W}>` +
				'<w:abstractNum w:abstractNumId="5">' +
				'<w:multiLevelType w:val="multilevel"/>' +
				'<w:name w:val="Custom Steps"/>' +
				'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="Step %1:"/></w:lvl>' +
				'<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1.%2)"/></w:lvl>' +
				'</w:abstractNum>' +
				'<w:abstractNum w:abstractNumId="6"><w:multiLevelType w:val="singleLevel"/><w:name w:val="Uno"/>' +
				'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="U%1."/></w:lvl></w:abstractNum>' +
				'<w:num w:numId="10"><w:abstractNumId w:val="5"/></w:num>' +
				'</w:numbering>',
		);
		const fld = (instr: string, saved?: string) =>
			saved === undefined
				? `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
				: `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${saved}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
		zip.file(
			'word/document.xml',
			`<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body>` +
				'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="10"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>' +
				fld('LISTNUM "custom steps"') +
				fld('LISTNUM "Custom Steps" \\l 2') +
				fld('LISTNUM') +
				fld('LISTNUM UnknownTemplate', 'saved') +
				fld('LISTNUM') +
				fld('LISTNUM Uno') +
				fld('LISTNUM Uno \\l 2') +
				'</w:body></w:document>',
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(model.numberingCatalog?.abstractNums['5']?.name).toBe('Custom Steps');
		// Word 16.0.20625's PDF of the same fields and definitions.
		expect(
			drawn(model)
				.map((item) => normal(item.text))
				.filter(Boolean),
		).toEqual(['Step I: item', 'Step II:', 'II.a)', 'II.b)', '1)', '2)', 'U1.', 'U2.']);

		// A named abstractNum without a w:num entry still resolves by name.
		const abstractOnly = {
			...model,
			numberingCatalog: {
				...model.numberingCatalog!,
				nums: {},
			},
		};
		const { listNumbers } = computeListNumbering(abstractOnly);
		expect(listNumbers.result(abstractOnly.blocks[1]!.id, 0)).toBe('Step I:');
		expect(listNumbers.result(abstractOnly.blocks[2]!.id, 0)).toBe('I.a)');
	});
});
