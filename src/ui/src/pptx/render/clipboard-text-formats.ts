import type { PptxElement } from 'ooxml-core/pptx';
import { presentationClipboardText } from 'ooxml-core/pptx/ui';

import { escapeHtml } from '../export/html-escape';

export type ClipboardFormats = Record<string, Blob | Promise<Blob>>;

/** Keep the first write in the user gesture. A failed preview must never
 * prevent copying the package, or displace a working picture with HTML. */
export async function writeClipboardFormats(
	write: (formats: ClipboardFormats) => Promise<void>,
	base: ClipboardFormats,
	rich: ClipboardFormats,
	picture?: Promise<Blob>,
): Promise<boolean> {
	const extra = Object.keys(rich).length > 0;
	if (picture) {
		const all = { ...base, 'image/png': picture };
		try {
			await write({ ...all, ...rich });
			return true;
		} catch (error) {
			if (extra) {
				try {
					await write(all);
					return true;
				} catch {
					// Try the text without the picture.
				}
			}
			if (!Object.keys(base).length) throw error;
		}
	}
	if (extra) {
		try {
			await write({ ...base, ...rich });
			return false;
		} catch {
			// Some clipboard implementations advertise types they reject on write.
		}
	}
	await write(base);
	return false;
}

/** The Clipboard API can reject an entire item for one unsupported type.
 * Only offer optional types explicitly advertised by this browser. `mark`, a random id, goes on the
 * formatted text, by which this copy is known again. */
export function clipboardTextFormats(
	item: { supports?: (type: string) => boolean } | undefined,
	slides: readonly (readonly PptxElement[])[],
	mark?: string,
	/** An attribute without a value to put next to it. */
	attribute?: string,
): Record<string, Blob> {
	try {
		const html = item?.supports?.('text/html');
		const rtf = item?.supports?.('text/rtf')
			? 'text/rtf'
			: item?.supports?.('application/rtf')
				? 'application/rtf'
				: undefined;
		if (!html && !rtf) return {};
		const rich = presentationClipboardText(slides);
		if (!rich) return {};
		return {
			...(html && {
				'text/html': new Blob(
					[
						mark
							? rich.html.replace(
									'<div',
									`<div${attribute ? ` ${attribute}` : ''} data-office-copy="${escapeHtml(mark)}"`,
								)
							: rich.html,
					],
					{ type: 'text/html' },
				),
			}),
			...(rtf && { [rtf]: new Blob([rich.rtf], { type: rtf }) }),
		};
	} catch {
		return {};
	}
}
