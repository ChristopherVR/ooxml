/** Read the browser's data synchronously. Load the converter only when the
 * clipboard supplies RTF without HTML. Keep plain text as the fallback. */
export function clipboardRtf(
	data: DataTransfer | null,
	html: string,
	plain: string,
	textOnly = false,
): Promise<{ html: string; text: string }> | undefined {
	if (!data || html || (textOnly && plain)) return;
	const source = data.getData('text/rtf') || data.getData('application/rtf');
	return readClipboardRtf(source, plain);
}

export function readClipboardRtf(source: string, plain = '') {
	if (!source || !/^\s*\{\\rtf1\b/i.test(source)) return;
	const fallback = { html: '', text: plain };
	return import('ooxml-core/docx/load')
		.then(({ rtfClipboardContent }) => rtfClipboardContent(source))
		.then(
			(content) => content ?? fallback,
			() => fallback,
		);
}
