import { DEFAULT_HTML_TEXT_PASTE_LIMITS } from '../../drawingml/html-text-paste';
import { blocksHtml } from '../content-controls/html-out';
import { blocksText } from '../content-controls/controls';
import { readRtf } from './rtf';

/** Read the text representation of RTF exposed by ClipboardEvent. The browser
 * has decoded literal Unicode characters. Preserve RTF's own hex escapes and
 * code-page declarations while representing these characters as UTF-16 units. */
export async function rtfClipboardContent(
	rtf: string,
): Promise<{ html: string; text: string } | undefined> {
	const limits = DEFAULT_HTML_TEXT_PASTE_LIMITS;
	if (!rtf || rtf.length > limits.maxInputLength || /\\bin\d+/i.test(rtf)) return;
	const source = rtf.replace(/\0+$/, '').replace(/[^\x00-\x7f]/g, (char) => {
		const unit = char.charCodeAt(0);
		return `{\\uc1\\u${unit >= 32768 ? unit - 65536 : unit}?}`;
	});
	if (source.length > limits.maxInputLength) return;
	const { model } = await readRtf(new TextEncoder().encode(source), undefined, true);
	if (model.blocks.length > limits.maxParagraphs) return;
	const text = blocksText(model.blocks);
	if (!text || text.length > limits.maxTextLength) return;
	const html = blocksHtml(model.blocks, model, true);
	return { text, html: html.length <= limits.maxInputLength ? html : '' };
}
