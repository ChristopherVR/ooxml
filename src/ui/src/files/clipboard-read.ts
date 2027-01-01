import { readClipboardRtf } from './clipboard-rtf';

/** Whether this browser lets a page ask for the clipboard at all; it can still refuse then. */
export function canReadSystemClipboard(): boolean {
	const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard;
	return Boolean(clipboard?.read ?? clipboard?.readText);
}

/** Whether the browser will let us read the clipboard; `true` when it cannot say. */
export async function clipboardReadAllowed(): Promise<boolean> {
	if (!canReadSystemClipboard()) return false;
	try {
		const status = await navigator.permissions?.query({ name: 'clipboard-read' as PermissionName });
		return status?.state !== 'denied';
	} catch {
		return true;
	}
}

/** Reads the async clipboard, asking for Word's HTML as written (stylesheet and markers kept). */
async function readClipboardItems(clipboard: Clipboard): Promise<ClipboardItems> {
	const read = clipboard.read.bind(clipboard) as (options?: object) => Promise<ClipboardItems>;
	try {
		return await read({ unsanitized: ['text/html'] });
	} catch (error) {
		// A browser that rejects the option (rather than the permission) reads sanitised HTML.
		if (error instanceof TypeError) return read();
		throw error;
	}
}

/** The clipboard's HTML and text (`null` for a type it does not hold). */
export interface ClipboardContents {
	html: string | null;
	text: string | null;
	/** An optional custom format from the same clipboard item as the HTML. */
	custom?: Blob;
	rtf?: { html: string; text: string };
	/** The clipboard's picture, read only when it is asked for. */
	picture?: File;
}

/** Picture types browsers let a page read from the clipboard, the scalable one first. */
const CLIPBOARD_PICTURES = ['image/svg+xml', 'image/png'];

/**
 * What the clipboard holds as HTML and as text, or `null` when the browser has no clipboard
 * API, and with `pictures` its picture too. Throws when it refuses to read (a denied permission).
 */
export async function readClipboardContents(
	pictures = false,
	customForHtml?: (html: string) => string | undefined,
): Promise<ClipboardContents | null> {
	const clipboard = typeof navigator === 'undefined' ? undefined : navigator.clipboard;
	if (!clipboard) return null;
	if (!clipboard.read) return { html: null, text: await clipboard.readText() };
	const contents: ClipboardContents = { html: null, text: null };
	for (const item of await readClipboardItems(clipboard)) {
		if (contents.html === null && item.types.includes('text/html')) {
			contents.html = await (await item.getType('text/html')).text();
			const format = customForHtml?.(contents.html);
			const custom = format && [format, `web ${format}`].find((key) => item.types.includes(key));
			if (custom) {
				try {
					contents.custom = await item.getType(custom);
				} catch {
					// A refused custom representation still leaves the HTML and text.
				}
			}
		}
		if (contents.text === null && item.types.includes('text/plain'))
			contents.text = await (await item.getType('text/plain')).text();
		const type = item.types.find((key) => key === 'text/rtf' || key === 'application/rtf');
		if (type && !contents.rtf) {
			try {
				const rich = await readClipboardRtf(await (await item.getType(type)).text());
				if (rich?.html) contents.rtf = rich;
			} catch {
				// A browser may advertise but refuse the optional rich representation.
			}
		}
		const image = CLIPBOARD_PICTURES.find((key) => item.types.includes(key));
		if (pictures && image && !contents.picture) {
			try {
				const blob = await item.getType(image);
				// Without a name: a file's name becomes the picture's alternative text.
				if (blob.size) contents.picture = new File([blob], '', { type: image });
			} catch {
				// The other formats stay on offer when the picture cannot be read.
			}
		}
	}
	if (contents.text === null && contents.rtf) contents.text = contents.rtf.text;
	return contents;
}
