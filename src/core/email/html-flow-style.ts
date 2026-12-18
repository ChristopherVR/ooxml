// What the flow records of an element's computed style: the decoration of a box, the style of
// a text run and the vertical margins of a block.

import type { BoxState, TextState } from './computed-style';
import type { EmailBackgroundImage } from './css-background';
import type { EmailBlockSpacing, EmailBoxStyle, EmailTextStyle } from './html-blocks';
import type { EmailStyleSheet } from './html-style';

export interface FlowContext {
	sheet: EmailStyleSheet;
	simplified: Set<string>;
	/** The body size, against which run sizes are recorded. */
	base: number;
	/** Tables and cells read so far, against the bounds for hostile markup. */
	tables: number;
	cells: number;
}

const MONOSPACE = /courier|consolas|mono|menlo|lucida console/i;
const round = (value: number) => Math.round(value * 100) / 100;

/** The decoration of a box, or `undefined` when it has none worth a box. */
export function boxStyle(box: BoxState, text: TextState): EmailBoxStyle | undefined {
	const style: EmailBoxStyle = {};
	if (box.background) style.background = box.background;
	const image = backgroundImage(box);
	if (image) style.backgroundImage = image;
	if (box.borders.some(Boolean)) style.borders = box.borders;
	if (box.padding.some((side) => side > 0))
		style.padding = box.padding.map((side) => round(Math.min(side, 500))) as typeof box.padding;
	const [, right, , left] = box.margin;
	if (typeof left === 'number' && left > 0) style.marginLeft = round(Math.min(left, 500));
	if (typeof right === 'number' && right > 0) style.marginRight = round(Math.min(right, 500));
	if (box.width) style.width = box.width;
	if (box.maxWidth) style.maxWidth = box.maxWidth;
	if (box.height) style.height = round(box.height);
	if (left === 'auto') style.align = right === 'auto' ? 'center' : 'right';
	else if (text.align === 'center' && (box.width || box.maxWidth)) style.align = 'center';
	// A narrower box starts at the right edge of a right-to-left container.
	else if (text.direction === 'rtl' && (box.width || box.maxWidth)) style.align = 'right';
	return Object.keys(style).length ? style : undefined;
}

/** Whether `url` names a picture the printer may draw: an attachment or inline data, never the web. */
export const localPicture = (url: string) => /^(?:cid|data):/i.test(url.trim());

/** The background picture of a box when it is an attachment or inline data. */
export function backgroundImage(box: BoxState): EmailBackgroundImage | undefined {
	const src = box.backgroundUrl;
	if (!box.backgroundImage || !src || !localPicture(src)) return undefined;
	const { repeat, size, position } = box.backgroundParts;
	return {
		src: src.trim(),
		repeat: repeat ?? 'repeat',
		...(size && { size }),
		...(position && { position }),
	};
}

/** The style of a text run, sizes against the body size `base`. */
export function runStyle(text: TextState, base: number): EmailTextStyle {
	const family = text.families.join(', ');
	return {
		...(text.bold && { bold: true }),
		...(text.italic && { italic: true }),
		...(text.underline && { underline: true }),
		...(text.strike && { strike: true }),
		...(MONOSPACE.test(family) && { monospace: true }),
		...(text.color && { color: text.color }),
		...(text.href && { href: text.href }),
		...(text.size !== base && { size: round(text.size) }),
		...(family && { family }),
		...(text.background && { background: text.background }),
		...(text.backgroundPad && { backgroundPad: text.backgroundPad }),
	};
}

/** A block's vertical margins. */
export function spacing(box: BoxState): EmailBlockSpacing {
	const [top, , bottom] = box.margin;
	return {
		...(typeof top === 'number' && top > 0 && { spaceBefore: round(Math.min(top, 500)) }),
		...(typeof bottom === 'number' && bottom > 0 && { spaceAfter: round(Math.min(bottom, 500)) }),
	};
}
