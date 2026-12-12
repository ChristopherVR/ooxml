/** Load the Word text patcher only when the user opens an embedded document. */
export async function readOleDocumentParagraphs(bytes: Uint8Array): Promise<string[] | undefined> {
	const word = await import('../../../docx/embedded');
	return word.readOleDocumentParagraphs(bytes);
}

export async function writeOleDocumentParagraphEdit(
	bytes: Uint8Array,
	paragraphIndex: number,
	text: string,
): Promise<Uint8Array> {
	const word = await import('../../../docx/embedded');
	return word.writeOleDocumentParagraphEdit(bytes, paragraphIndex, text);
}
