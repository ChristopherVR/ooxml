import { openZip } from '../opc/zip-limits';

const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const TEMPLATE_TYPE = `${WORD}.template.main+xml`;
const DOCUMENT_TYPE = `${WORD}.document.main+xml`;

/**
 * A new document from a Word template (`.dotx`), as Word's File > New makes one: the same package
 * with the main part typed as a document, so it can be saved as a `.docx`. A file that is not a
 * macro-free Word template is refused.
 */
export async function docxFromTemplate(bytes: Uint8Array): Promise<Uint8Array> {
	const zip = await openZip(bytes);
	const types = await zip.file('[Content_Types].xml')?.async('string');
	if (!types?.includes(TEMPLATE_TYPE)) throw new Error('This file is not a Word template (.dotx)');
	zip.file('[Content_Types].xml', types.replace(TEMPLATE_TYPE, DOCUMENT_TYPE));
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
