// Test-only: packages whose body holds `w:altChunk` elements and the parts they name.
import JSZip from 'jszip';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

export interface ChunkPart {
	/** The file name in `word/`, such as `chunk1.html`; its extension declares the content type. */
	name: string;
	contentType: string;
	content: string | Uint8Array;
	/** The target is outside the package. */
	external?: string;
}

export const chunkElement = (index: number, keepSource = false): string =>
	keepSource
		? `<w:altChunk r:id="chunk${index}"><w:altChunkPr><w:matchSrc/></w:altChunkPr></w:altChunk>`
		: `<w:altChunk r:id="chunk${index}"/>`;

/** A document with this body and optional styles; chunk `n` (from 1) is `parts[n - 1]`. */
export async function altChunkDocx(
	body: string,
	parts: readonly ChunkPart[],
	styles?: string,
): Promise<Uint8Array> {
	const zip = new JSZip();
	const defaults = new Map(parts.map((part) => [part.name.split('.').pop()!, part.contentType]));
	zip.file(
		'[Content_Types].xml',
		`<?xml version="1.0"?><Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${[
			...defaults,
		]
			.map(([extension, type]) => `<Default Extension="${extension}" ContentType="${type}"/>`)
			.join('')}<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>${
			styles ? `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>` : ''
		}</Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<?xml version="1.0"?><Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="${PKG}/relationships">${
			styles ? `<Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/>` : ''
		}${parts
			.map(
				(part, index) =>
					`<Relationship Id="chunk${index + 1}" Type="${R}/aFChunk" Target="${part.external ?? part.name}"${part.external ? ' TargetMode="External"' : ''}/>`,
			)
			.join('')}</Relationships>`,
	);
	const ns = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${ns} xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	if (styles)
		zip.file('word/styles.xml', `<?xml version="1.0"?><w:styles ${ns}>${styles}</w:styles>`);
	for (const part of parts) if (!part.external) zip.file(`word/${part.name}`, part.content);
	return zip.generateAsync({ type: 'uint8array' });
}

export const htmlPart = (content: string, name = 'chunk.html'): ChunkPart => ({
	name,
	contentType: 'text/html',
	content,
});

export const docxPart = (content: Uint8Array, name = 'chunk.docx'): ChunkPart => ({
	name,
	contentType: `${WML}.document.main+xml`,
	content,
});
