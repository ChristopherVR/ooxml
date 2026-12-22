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

/** A header, footer or notes part of the document. */
export interface StoryPart {
	kind: 'header' | 'footer' | 'footnotes' | 'endnotes';
	/** What the part's root element holds. */
	content: string;
}

const ROOTS = { header: 'hdr', footer: 'ftr', footnotes: 'footnotes', endnotes: 'endnotes' };

/**
 * A document with this body and optional styles; chunk `n` (from 1) is `parts[n - 1]`, in the main
 * part and in every story. Story `n` is related as `story` and its number.
 */
export async function altChunkDocx(
	body: string,
	parts: readonly ChunkPart[],
	styles?: string,
	stories: readonly StoryPart[] = [],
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
		}${stories
			.map(
				({ kind }, index) =>
					`<Override PartName="/word/${kind}${index + 1}.xml" ContentType="${WML}.${kind}+xml"/>`,
			)
			.join('')}</Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<?xml version="1.0"?><Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	const chunks = parts
		.map(
			(part, index) =>
				`<Relationship Id="chunk${index + 1}" Type="${R}/aFChunk" Target="${part.external ?? part.name}"${part.external ? ' TargetMode="External"' : ''}/>`,
		)
		.join('');
	const relationships = (content: string) =>
		`<?xml version="1.0"?><Relationships xmlns="${PKG}/relationships">${content}</Relationships>`;
	zip.file(
		'word/_rels/document.xml.rels',
		relationships(
			`${styles ? `<Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/>` : ''}${stories
				.map(
					({ kind }, index) =>
						`<Relationship Id="story${index + 1}" Type="${R}/${kind}" Target="${kind}${index + 1}.xml"/>`,
				)
				.join('')}${chunks}`,
		),
	);
	const ns = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
	const sectionStories = stories
		.map(({ kind }, index) =>
			kind === 'header' || kind === 'footer'
				? `<w:${kind}Reference w:type="default" r:id="story${index + 1}"/>`
				: '',
		)
		.join('');
	for (const [index, { kind, content }] of stories.entries()) {
		const name = `${kind}${index + 1}.xml`;
		const root = `w:${ROOTS[kind]}`;
		zip.file(
			`word/${name}`,
			`<?xml version="1.0"?><${root} ${ns} xmlns:r="${R}">${content}</${root}>`,
		);
		zip.file(`word/_rels/${name}.rels`, relationships(chunks));
	}
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${ns} xmlns:r="${R}"><w:body>${body}<w:sectPr>${sectionStories}</w:sectPr></w:body></w:document>`,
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
