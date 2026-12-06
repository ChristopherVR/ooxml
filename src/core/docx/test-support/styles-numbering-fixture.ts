import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS = `xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"`;
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

/** A package of a body, with a styles and a numbering part when given. */
export async function wordPackage(parts: {
	body: string;
	styles?: string;
	numbering?: string;
}): Promise<Uint8Array> {
	const zip = new JSZip();
	const extra = [
		...(parts.numbering !== undefined ? [['numbering', 'numbering']] : []),
		...(parts.styles !== undefined ? [['styles', 'styles']] : []),
	];
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>${extra.map(([part, type]) => `<Override PartName="/word/${part}.xml" ContentType="${TYPE}.${type}+xml"/>`).join('')}</Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${REL}">${extra.map(([part], i) => `<Relationship Id="rId${i + 1}" Type="${OFFICE}/${part}" Target="${part}.xml"/>`).join('')}</Relationships>`,
	);
	if (parts.styles !== undefined)
		zip.file('word/styles.xml', `<w:styles ${NS}>${parts.styles}</w:styles>`);
	if (parts.numbering !== undefined)
		zip.file('word/numbering.xml', `<w:numbering ${NS}>${parts.numbering}</w:numbering>`);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${parts.body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** A paragraph with one run of `text`, its `w:pPr` and run `w:rPr` children given as XML. */
export const para = (text: string, pPr = '', rPr = ''): string =>
	`<w:p><w:pPr>${pPr}</w:pPr><w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

export const numPr = (numId: number, ilvl = 0): string =>
	`<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;

const level = (ilvl: number, numFmt: string, text: string, extra = ''): string =>
	`<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (ilvl + 1)}" w:hanging="360"/></w:pPr>${extra}</w:lvl>`;

/**
 * Style-linked numbering as Word 16 measured it (Range.ListFormat.ListString): numbering style
 * `ListStyleA` names list 1 (abstractNum 0, `w:styleLink`); abstractNums 1 and 2 link to it with
 * `w:numStyleLink`. Lists of abstractNum 1 share one counter, lists 1 and 6 count on their own.
 */
export const styleLinkCase = {
	styles:
		'<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>' +
		'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
		'<w:style w:type="numbering" w:styleId="ListStyleA"><w:name w:val="List Style A"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>' +
		`<w:style w:type="paragraph" w:styleId="ListPara"><w:name w:val="List Para"/><w:basedOn w:val="Normal"/><w:pPr>${numPr(2).replace(/<w:ilvl[^>]*>/, '')}</w:pPr></w:style>` +
		`<w:style w:type="paragraph" w:styleId="ListParaL2"><w:name w:val="List Para L2"/><w:basedOn w:val="Normal"/><w:pPr>${numPr(2, 1)}</w:pPr></w:style>`,
	numbering:
		`<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:styleLink w:val="ListStyleA"/>${level(0, 'upperRoman', '%1.')}${level(1, 'lowerLetter', '%1.%2)')}</w:abstractNum>` +
		'<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="ListStyleA"/></w:abstractNum>' +
		'<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="ListStyleA"/></w:abstractNum>' +
		'<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
		'<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
		'<w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>' +
		'<w:num w:numId="4"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>' +
		'<w:num w:numId="6"><w:abstractNumId w:val="2"/></w:num>' +
		'<w:num w:numId="7"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="(%1)"/></w:lvl></w:lvlOverride></w:num>',
	body: [
		para('L1', numPr(2)),
		para('L2', numPr(2)),
		para('L3', numPr(1)),
		para('L4', numPr(3)),
		para('L5', numPr(2, 1)),
		para('L6', '<w:pStyle w:val="ListPara"/>'),
		para('L7', '<w:pStyle w:val="ListParaL2"/>'),
		para('L8', numPr(4)),
		para('L9', numPr(4)),
		para('L10', numPr(2)),
		para('L11', numPr(6)),
		para('L12', numPr(7)),
		para('L13', numPr(7)),
		para('L14', numPr(1)),
	].join(''),
	/** Word 16.0.20625's list strings for the body's paragraphs. */
	word: [
		'I.',
		'II.',
		'I.',
		'III.',
		'III.a)',
		'IV.',
		'IV.a)',
		'V.',
		'VI.',
		'VII.',
		'I.',
		'(8)',
		'(9)',
		'II.',
	],
};
