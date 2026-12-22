import type {
	CombineDocumentsOptions,
	CombineDocumentsResult,
	CompareDocumentsOptions,
	CompareDocumentsResult,
} from './types';

export { revisionSpans, type RevisionSpan } from './spans';
export * from './types';

/** Compares two documents as tracked changes. Load the comparison engine only when requested. */
export async function compareDocuments(
	original: Uint8Array | ArrayBuffer,
	revised: Uint8Array | ArrayBuffer,
	options: CompareDocumentsOptions,
): Promise<CompareDocumentsResult> {
	const { compareDocuments: compare } = await import('./compare');
	return compare(original, revised, options);
}

/** Combines two reviewed copies of one document, keeping each reviewer's tracked changes. */
export async function combineDocuments(
	original: Uint8Array | ArrayBuffer,
	revised: Uint8Array | ArrayBuffer,
	options: CombineDocumentsOptions,
): Promise<CombineDocumentsResult> {
	const { combineDocuments: combine } = await import('./compare');
	return combine(original, revised, options);
}
