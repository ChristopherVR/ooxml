// What the flow records of an element's computed style: the decoration of a box, the style of
// a text run and the vertical margins of a block.

import type { BoxState, TextState } from './computed-style';
import type { EmailBackgroundImage } from './css-background';
import type {
	EmailBlock,
	EmailBlockSpacing,
	EmailBoxRow,
	EmailBoxStyle,
	EmailTable,
	EmailTableCell,
	EmailTextStyle,
} from './html-blocks';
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

/** `points` as the width of the content, without what `box-sizing: border-box` counts in it. */
export const contentWidth = ({ borderBox, padding, borders }: BoxState, points: number) =>
	borderBox ? Math.max(points - horizontalFrame({ padding, borders }), 0) : points;

/** Boxes side by side as a row; `at` says where it sits when it does not fill its column. */
export function boxRow(
	cells: EmailTableCell[],
	boxes: EmailBoxRow,
	at: string | undefined,
	text: TextState,
): EmailTable {
	const rtl = text.direction === 'rtl';
	const style: EmailBoxStyle = {};
	if (at === 'center') style.align = at;
	else if (at === 'stretch') style.width = { percent: 100 };
	if (
		at === 'right' ||
		(!/^(?:left|center)$/.test(at ?? '') && rtl !== /^(?:flex-)?end$/.test(at ?? ''))
	)
		style.align = 'right';
	return {
		kind: 'table',
		rows: [{ cells }],
		style,
		cellSpacing: 0,
		collapse: false,
		...(rtl && { rtl }),
		boxes,
	};
}

/** An item of a grid as a block of its own, for one that stands under another. */
export function itemBlocks({ blocks, style, height }: EmailTableCell): EmailBlock[] {
	const own = { ...style, ...(height && { height }) };
	return Object.keys(own).length ? [{ kind: 'box', blocks, style: own }] : blocks;
}

/** The horizontal padding, borders and margins of a box style. */
export function horizontalFrame(style: EmailBoxStyle, margins = true): number {
	const [, padRight = 0, , padLeft = 0] = style.padding ?? [];
	const borders = (style.borders?.[1]?.width ?? 0) + (style.borders?.[3]?.width ?? 0);
	return (
		padLeft +
		padRight +
		borders +
		(margins ? (style.marginLeft ?? 0) + (style.marginRight ?? 0) : 0)
	);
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
