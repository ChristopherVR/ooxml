import JSZip from 'jszip';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (content: string, extra = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${extra}</w:tcPr>${content}</w:tc>`;

/**
 * Three columns and three rows of the kind that used to open with a notice: a field and a
 * bookmark in its cells, the bookmark running from the first row into the second, a row inserted
 * with Track Changes and a vertical merge down the first column.
 */
const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>
<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
<w:tr>${cell(para('A1'), '<w:vMerge w:val="restart"/>')}${cell(`<w:p><w:bookmarkStart w:id="1" w:name="Span"/><w:r><w:t>A2</w:t></w:r></w:p>`)}${cell(`<w:p><w:fldSimple w:instr=" SEQ Item "><w:r><w:t>A3</w:t></w:r></w:fldSimple></w:p>`)}</w:tr>
<w:tr>${cell('<w:p/>', '<w:vMerge/>')}${cell(`<w:p><w:r><w:t>B2</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`)}${cell(para('B3'))}</w:tr>
<w:tr><w:trPr><w:ins w:id="9" w:author="Test User" w:date="2026-12-06T00:00:00Z"/></w:trPr>${cell(para('C1'))}${cell(para('C2'))}${cell(para('C3'))}</w:tr></w:tbl>`;

/**
 * Rows of different lengths, as older Word versions and other writers save them: a legacy
 * horizontal merge (`hMerge`) in the first row, a second row starting one column in
 * (`gridBefore`) and a third row inside custom XML.
 */
const offsets = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>
<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
<w:tr>${cell(para('X1'), '<w:hMerge w:val="restart"/>')}${cell('<w:p/>', '<w:hMerge/>')}${cell(para('X3'))}</w:tr>
<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="2000" w:type="dxa"/></w:trPr>${cell(para('Y2'))}${cell(para('Y3'))}</w:tr>
<w:customXml w:uri="urn:example" w:element="line"><w:tr>${cell(para('Z1'))}${cell(para('Z2'))}${cell(para('Z3'))}</w:tr></w:customXml></w:tbl>`;

/** A document holding the table and a closing paragraph. */
export async function complexTableFixture(body = table): Promise<Buffer> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${body}${para('After')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

/** The table with rows of different lengths, legacy merges and custom XML. */
export const offsetTableFixture = (): Promise<Buffer> => complexTableFixture(offsets);
