import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { Paragraph } from './model';
import { computeListLabels } from './numbering-format';
import { createListDefinition } from './numbering-editing';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { numPr, para, styleLinkCase, wordPackage } from './test-support/styles-numbering-fixture';

const labelsOf = async (bytes: Uint8Array) => {
	const { model } = await loadDocx(bytes);
	const labels = computeListLabels(model);
	return model.blocks.map((block) => labels.get(block.id)?.text);
};

describe('style-linked numbering', () => {
	it("draws numStyleLink lists from the numbering style's list, counting as Word 16 does", async () => {
		const bytes = await wordPackage(styleLinkCase);
		expect(await labelsOf(bytes)).toEqual(styleLinkCase.word);
		const { model } = await loadDocx(bytes);
		expect(model.numberingCatalog?.abstractNums['1']).toMatchObject({
			numStyleLink: 'ListStyleA',
			linkedNumId: '1',
		});
		expect(model.numberingCatalog?.abstractNums['0']?.styleLink).toBe('ListStyleA');
		expect(model.warnings.join('\n')).not.toMatch(/not resolved/);
	});

	it('keeps the source numbering part and the labels through an edit and save', async () => {
		const bytes = await wordPackage(styleLinkCase);
		const loaded = await loadDocx(bytes);
		const first = loaded.model.blocks[0] as Paragraph;
		first.runs[0]!.text = 'Edited';
		const output = await JSZip.loadAsync(await loaded.save(loaded.model));
		const input = await JSZip.loadAsync(bytes);
		expect(await output.file('word/numbering.xml')!.async('string')).toBe(
			await input.file('word/numbering.xml')!.async('string'),
		);
		expect(await labelsOf(await output.generateAsync({ type: 'uint8array' }))).toEqual(
			styleLinkCase.word,
		);
	});

	it('warns and keeps the own levels when the linked numbering style names no list', async () => {
		const bytes = await wordPackage({
			body: para('x', numPr(2)),
			numbering:
				'<w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="Missing"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>',
		});
		const { model } = await loadDocx(bytes);
		expect(await labelsOf(bytes)).toEqual(['i.']);
		expect(model.warnings.join('\n')).toContain(
			'Numbering style "Missing" of abstractNum 1 names no list',
		);
	});
});

describe('custom number formats (MS-DOCX 2.4)', () => {
	const customLevel = (format: string) =>
		`<w:lvl w:ilvl="0"><w:start w:val="1"/><mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="${format}"/></mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent><w:lvlText w:val="%1."/></w:lvl>`;

	it('reads the custom format Word writes in mc:AlternateContent and draws it', async () => {
		const bytes = await wordPackage({
			body: [para('a', numPr(1)), para('b', numPr(1)), para('c', numPr(2))].join(''),
			numbering: `<w:abstractNum w:abstractNumId="0">${customLevel('001, 002, 003, ...')}</w:abstractNum><w:abstractNum w:abstractNumId="1">${customLevel('α, β, γ, ...')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="16"/></w:lvlOverride></w:num>`,
		});
		const { model } = await loadDocx(bytes);
		expect(model.numberingCatalog?.abstractNums['0']?.levels[0]).toMatchObject({
			numFmt: 'custom',
			numFmtFormat: '001, 002, 003, ...',
		});
		expect(await labelsOf(bytes)).toEqual(['001.', '002.', 'ιστ.']);
	});

	it('writes a new custom level as Word does and reads it back', async () => {
		const { catalog, numId } = createListDefinition(undefined, [
			{
				level: 0,
				start: 1,
				numFmt: 'custom',
				numFmtFormat: '0001, 0002, 0003, ...',
				lvlText: '%1)',
			},
		]);
		const model = {
			...(await loadDocx(await wordPackage({ body: para('x') }))).model,
			numberingCatalog: catalog,
		};
		model.blocks = [{ ...(model.blocks[0] as Paragraph), numbering: { numId, level: 0 } }];
		const bytes = await saveDocx(model);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/numbering.xml')!.async('string');
		expect(xml).toMatch(
			/<mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="0001, 0002, 0003, \.\.\."\/><\/mc:Choice><mc:Fallback><w:numFmt w:val="decimal"\/><\/mc:Fallback><\/mc:AlternateContent>/,
		);
		expect(xml).toMatch(/mc:Ignorable="[^"]*w14/);
		expect(await labelsOf(bytes)).toEqual(['0001)']);
	});
});
