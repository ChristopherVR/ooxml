import type { DocumentModel } from '../docx/index';
import { packageContextOf } from '../docx/save-context';
import { readEmbeddedPackage } from '../opc/index';

/** The bytes of a file embedded in a document as it was opened; `undefined` for a new document. */
export async function embeddedInDocument(
	model: DocumentModel,
	partName: string,
): Promise<Uint8Array | undefined> {
	const context = packageContextOf(model);
	return context && (await readEmbeddedPackage(context.original, partName)).bytes;
}
