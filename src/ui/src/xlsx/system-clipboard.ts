/** Browser formats used by both cell ranges and the label of an embedded file. */
export interface PasteData {
	html?: string;
	text?: string;
}

/** What reached the system clipboard: only the HTML can carry the marker of an embedded file. */
export async function writeClipboard(payload: {
	tsv: string;
	html: string;
}): Promise<'html' | 'text' | undefined> {
	const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard;
	try {
		if (clipboard?.write && typeof ClipboardItem !== 'undefined') {
			await clipboard.write([
				new ClipboardItem({
					'text/plain': new Blob([payload.tsv], { type: 'text/plain' }),
					'text/html': new Blob([payload.html], { type: 'text/html' }),
				}),
			]);
			return 'html';
		}
		if (clipboard?.writeText) {
			await clipboard.writeText(payload.tsv);
			return 'text';
		}
	} catch {
		// The grid can still paste the internal copy.
	}
	return undefined;
}

/** An unavailable API, a permission error and an empty clipboard are distinct outcomes. */
export async function readClipboard(): Promise<PasteData | undefined> {
	const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard;
	if (clipboard?.read) {
		const items = await clipboard.read();
		let html = '';
		let text = '';
		for (const item of items) {
			if (!html && item.types.includes('text/html'))
				html = await (await item.getType('text/html')).text();
			if (!text && item.types.includes('text/plain'))
				text = await (await item.getType('text/plain')).text();
		}
		return { html, text };
	}
	if (clipboard?.readText) return { text: await clipboard.readText() };
	return undefined;
}
