/** `source` as HTML and text. Every editor names the files it loads on demand, and the reader has
 * many: this module, which loads first, keeps their list out of the editors' start. */
export const readRtf = async (source: string) =>
	(await import('ooxml-core/docx/load')).rtfClipboardContent(source);
