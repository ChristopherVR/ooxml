import { DEFAULT_HTML_TEXT_PASTE_LIMITS } from 'ooxml-core/drawingml';
import type { MathmlReader } from 'ooxml-core/math';
import type { ShapePptxElement, TextPptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types';
import { newEquationElement, newTextElement } from './editor-insert';
import { htmlToPasteSegments } from './html-text-paste';
import { isEquationOnlyText } from './text-run-meta';
import { estimateTextWidth } from './text-wrap-estimate';

/** A canvas paste starts a new paragraph body. Preserve the first paragraph's
 * list and indentation too, since there is no existing paragraph to join. */
export function clipboardTextBox(
	html: string,
	plain: string,
	size: CanvasSize,
	textOnly: boolean,
	math?: MathmlReader,
): TextPptxElement | undefined {
	const box = newTextElement();
	const base = box.textStyle ?? {};
	const rich =
		html && (!textOnly || !plain)
			? htmlToPasteSegments(
					html,
					base,
					textOnly ? 'keep-text-only' : 'keep-source-formatting',
					undefined,
					'text-box',
					undefined,
					math,
				)
			: undefined;
	const text = rich?.text ?? plain;
	if (!text || text.length > DEFAULT_HTML_TEXT_PASTE_LIMITS.maxTextLength || !text.trim())
		return undefined;
	box.text = text.replace(/\r\n?/gu, '\n');
	if (rich) box.textSegments = rich.segments;
	box.textStyle = { ...base, autoFit: true, autoFitMode: 'shrink' };
	if (isEquationOnlyText(rich?.segments)) {
		// The same box that Insert > Equation makes.
		const { name, width, height, textStyle } = newEquationElement() as ShapePptxElement;
		for (const segment of rich!.segments) segment.style = { ...segment.style, ...textStyle };
		Object.assign(box, { name, width, height, textStyle: { ...box.textStyle, ...textStyle } });
	}
	const font =
		rich?.segments.reduce(
			(largest, run) => Math.max(largest, run.style?.fontSize ?? 0),
			base.fontSize ?? 18,
		) ??
		base.fontSize ??
		18;
	const lines = box.text.split('\n');
	const widths = lines.map((line) => estimateTextWidth(line, font));
	const widest = widths.reduce((max, width) => Math.max(max, width), 0);
	box.width = Math.min(size.width, Math.max(box.width, widest + 2 * font));
	const usable = Math.max(1, box.width - 2 * font);
	const rows = widths.reduce((n, width) => n + Math.max(1, Math.ceil(width / usable)), 0);
	box.height = Math.min(size.height, Math.max(box.height, (rows * 1.2 + 1) * font));
	box.x = (size.width - box.width) / 2;
	box.y = (size.height - box.height) / 2;
	return box;
}
