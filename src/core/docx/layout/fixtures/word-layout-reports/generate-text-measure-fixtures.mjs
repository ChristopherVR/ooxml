// Regenerates the text measurement fixtures of #444 and #445 from the paragraphs quoted in those
// issues (the reporter attached no Word files). Run: node generate-text-measure-fixtures.mjs
import { writeFile } from 'node:fs/promises';
import JSZip from 'jszip';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships';
const types = 'http://schemas.openxmlformats.org/package/2006/content-types';

async function build(name, body) {
	const zip = new JSZip();
	const part = (path, xml) =>
		zip.file(path, xml, { date: new Date('2000-01-01T00:00:00Z'), createFolders: false });
	part(
		'[Content_Types].xml',
		`<Types xmlns="${types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`,
	);
	part(
		'_rels/.rels',
		`<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	part(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="${office}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${office}/settings" Target="settings.xml"/></Relationships>`,
	);
	part(
		'word/settings.xml',
		`<w:settings xmlns:w="${w}"><w:defaultTabStop w:val="708"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	part(
		'word/styles.xml',
		`<w:styles xmlns:w="${w}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`,
	);
	// A4 with 2.5 cm margins: a 604.80 px text column.
	part(
		'word/document.xml',
		`<w:document xmlns:w="${w}" xmlns:r="${office}" xmlns:mc="${mc}" xmlns:w14="${w14}" mc:Ignorable="w14"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	await writeFile(
		new URL(`${name}.docx`, import.meta.url),
		await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }),
	);
}

// #444: Calibri 12 pt full of "tt", "ff" and "ti", with and without an explicit "none".
const ligatures = (extra) =>
	`<w:p><w:pPr><w:ind w:right="1406"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="24"/><w:lang w:val="en-US"/>${extra}</w:rPr><w:t>Lorem ipsum mattis sagittis efficitur attulit officia mattis sagittis efficitur mattis ipsum lorem.</w:t></w:r></w:p>`;
await build('issue-444-ligatures-default', ligatures(''));
await build('issue-444-ligatures-none-control', ligatures('<w14:ligatures w14:val="none"/>'));

// #445: seven Arial paragraphs whose right indent steps by one twip across a line-break threshold.
const sweep = (halfPoints, firstIndent) =>
	Array.from(
		{ length: 7 },
		(_, index) =>
			`<w:p><w:pPr><w:spacing w:after="120"/><w:ind w:right="${firstIndent + index}"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="${halfPoints}"/><w:lang w:val="en-US"/></w:rPr><w:t>Lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor ut labore et dolore magna.</w:t></w:r></w:p>`,
	).join('');
await build('issue-445-font-size-11pt', sweep(22, 560));
await build('issue-445-font-size-12pt-control', sweep(24, 518));
