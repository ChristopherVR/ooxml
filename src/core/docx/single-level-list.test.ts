import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';
import { computeListLabels } from './numbering-format';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const levels = [0, 1, 1, 0, 2, 0];

async function fixture(type: string | undefined, deeper = '') {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/numbering" Target="numbering.xml"/></Relationships>`,
	);
	const items = levels
		.map(
			(level, i) =>
				`<w:p><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>Item ${i}</w:t></w:r></w:p>`,
		)
		.join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${items}<w:sectPr/></w:body></w:document>`,
	);
	const kind = type ? `<w:multiLevelType w:val="${type}"/>` : '';
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${w}"><w:abstractNum w:abstractNumId="9">${kind}<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl>${deeper}</w:abstractNum><w:num w:numId="4"><w:abstractNumId w:val="9"/></w:num></w:numbering>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const level1 =
	'<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>';

// R-niveau-absent (Word 16, mode 15): a single-level list numbers every ilvl with its level 0,
// counter and indents included, even when a deeper level is defined (lists A and D); a list of
// another type draws nothing for an undefined level (lists B, C, F). 07/M-07 number their ilvl 1
// items 8) to 15) this way.
it('numbers every level of a single-level list with level 0', async () => {
	for (const deeper of ['', level1]) {
		const { model } = await loadDocx(await fixture('singleLevel', deeper));
		const labels = computeListLabels(model);
		expect(model.blocks.map((p) => labels.get(p.id)?.text)).toEqual([
			'1)',
			'2)',
			'3)',
			'4)',
			'5)',
			'6)',
		]);
		expect(model.blocks.map((p) => labels.get(p.id)?.indentLeftTwips)).toEqual(
			levels.map(() => 360),
		);
	}
});

it('draws no marker for an undefined level of a multilevel list', async () => {
	for (const type of ['hybridMultilevel', 'multilevel', undefined]) {
		const { model } = await loadDocx(await fixture(type));
		const labels = computeListLabels(model);
		expect(model.blocks.map((p) => labels.get(p.id)?.text)).toEqual([
			'1)',
			undefined,
			undefined,
			'2)',
			undefined,
			'3)',
		]);
	}
});
