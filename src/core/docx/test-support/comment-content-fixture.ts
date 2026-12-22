// Test-only: a package whose comment holds pictures, tables or anything else.
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
/** The bytes of the picture part the comments can name as `rId1`. */
export const COMMENT_PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
export const commentText = (value: string, props = '') =>
	`<w:r>${props}<w:t xml:space="preserve">${value}</w:t></w:r>`;
export const commentCell = (value: string) =>
	`<w:tc><w:tcPr/><w:p>${commentText(value)}</w:p></w:tc>`;
export const COMMENT_PICTURE =
	'<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="190500" cy="95250"/><wp:docPr id="1" name="P" descr="A map"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

/** A package with one comment that holds `comment`; `links` are its link targets by relationship id. */
export async function commentDocx(
	comment: string,
	links: Record<string, string> = {},
): Promise<Uint8Array> {
	const zip = new JSZip();
	const ns = `xmlns:w="${W}" xmlns:r="${R}"`;
	const rels = (content: string) =>
		`<Relationships xmlns="${PKG}/relationships">${content}</Relationships>`;
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		rels(`<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`),
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels(`<Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/>`),
	);
	zip.file(
		'word/_rels/comments.xml.rels',
		rels(
			`<Relationship Id="rId1" Type="${R}/image" Target="media/image1.png"/>${Object.entries(links)
				.map(
					([id, target]) =>
						`<Relationship Id="${id}" Type="${R}/hyperlink" Target="${target}" TargetMode="External"/>`,
				)
				.join('')}`,
		),
	);
	zip.file('word/media/image1.png', COMMENT_PNG);
	zip.file(
		'word/document.xml',
		`<w:document ${ns}><w:body><w:p><w:commentRangeStart w:id="0"/>${commentText('body')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/comments.xml',
		`<w:comments ${ns}><w:comment w:id="0" w:author="Ada">${comment}</w:comment></w:comments>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
