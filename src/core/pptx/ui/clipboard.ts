import type { PptxElement } from '../core/types';
import { clipboardRichText } from '../../text/clipboard-rich';
import { visibleElementText } from '../editor/render/slide-search';

export function presentationClipboardPreview(elements: readonly PptxElement[]): string {
	return elements
		.map((element) => visibleElementText(element))
		.filter(Boolean)
		.join('\n');
}

/** Render just the selected content. Notes and the package's private XML
 * stay out of external text formats. Match the plain preview's separators. */
export function presentationClipboardText(slides: readonly (readonly PptxElement[])[]) {
	function* runs() {
		let first = true;
		for (const elements of slides) {
			if (!first) yield { text: '\n\n' };
			first = false;
			let separate = false;
			for (const element of elements) {
				const text = visibleElementText(element);
				if (!text) continue;
				if (separate) yield { text: '\n' };
				separate = true;
				if (element.type === 'text' || element.type === 'shape' || element.type === 'connector') {
					const base = 'textStyle' in element ? element.textStyle : undefined;
					if (element.textSegments?.length) {
						for (const segment of element.textSegments)
							yield { text: segment.text, style: { ...base, ...segment.style } };
					} else yield { text, style: base ?? {} };
				} else yield { text };
			}
		}
	}
	return clipboardRichText(runs());
}
