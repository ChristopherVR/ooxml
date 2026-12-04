// Blocks stacked in a column: paragraphs (`layout-text`), rules, decorated boxes and tables
// (`layout-table`), with collapsed vertical margins. A box paints its background and borders
// beside every slice of its content, so a long box still breaks across pages.

import type { PdfImageResource } from '../pdf/write/index';
import type { EmailBlock, EmailBoxStyle, EmailInline, EmailParagraph } from './html-blocks';
import type { Op, Run, Slice } from './layout-ops';
import { paragraphSlices, type Item, type TextMeasure } from './layout-text';

export interface LayoutContext {
	flow: TextMeasure & { family(run: Pick<Run, 'family' | 'monospace'>): string };
	/** The body font size. */
	base: number;
	pictures: { resolve(src: string): PdfImageResource | undefined };
	/** Paint background colours; when false, text is still kept legible on white. */
	backgrounds: boolean;
	/** The tallest a picture may be, in layout points (a page). */
	maxImageHeight: number;
	/** Framed boxes around the content being laid out (they repeat their frame on every line). */
	frames: number;
	/** Set when boxes nested past `MAX_FRAMED_BOXES` lost their backgrounds and borders. */
	unframed: boolean;
	/** Lays out a table; injected to keep the modules acyclic. */
	table(
		block: Extract<EmailBlock, { kind: 'table' }>,
		x: number,
		width: number,
		background: string,
		context: LayoutContext,
	): Slice[];
}

const RULE = '999999';
/**
 * Framed boxes one line may sit in. Each repeats its frame beside every line it holds, so frames
 * cost depth times lines; deeper boxes keep their spacing but lose their background and borders.
 */
export const MAX_FRAMED_BOXES = 12;

/** The paragraph's inlines as line items: runs, line breaks, pictures and padding. */
export function paragraphItems(
	paragraph: EmailParagraph,
	size: number,
	width: number,
	context: LayoutContext,
): Item[] {
	const items: Item[] = [];
	const background = (fill: string | undefined) => (context.backgrounds ? fill : undefined);
	for (const inline of paragraph.inlines) {
		if (inline.kind === 'text') {
			const { kind: _kind, background: fill, ...style } = inline;
			const run: Run = { ...style, size: inline.size ?? size };
			const shown = background(fill);
			if (shown) run.background = shown;
			else delete run.backgroundPad;
			items.push({ kind: 'text', run });
		} else if (inline.kind === 'break') items.push({ kind: 'text', run: { text: '\n', size } });
		else if (inline.kind === 'space') {
			const fill = background(inline.background);
			items.push({
				kind: 'atom',
				width: inline.width,
				height: 0,
				...(fill && { background: fill, pad: inline.backgroundPad ?? 0 }),
			});
		} else items.push(...pictureItems(inline, size, width, context));
	}
	return items;
}

function pictureItems(
	inline: Extract<EmailInline, { kind: 'image' }>,
	size: number,
	width: number,
	context: LayoutContext,
): Item[] {
	const resource = context.pictures.resolve(inline.src);
	if (!resource)
		return inline.alt
			? [{ kind: 'text', run: { text: `[${inline.alt}]`, size, italic: true } }]
			: [];
	let w = (inline.width ?? resource.width) * 0.75;
	let h = (inline.height ?? resource.height) * 0.75;
	if (inline.width && !inline.height) h = (w * resource.height) / resource.width;
	if (inline.height && !inline.width) w = (h * resource.width) / resource.height;
	const fit = Math.min(1, width / w, context.maxImageHeight / h);
	if (!(w * fit > 0 && h * fit > 0)) return [];
	return [{ kind: 'atom', width: w * fit, height: h * fit, resource }];
}

/** The size of a paragraph's own text. */
const paragraphSize = (paragraph: EmailParagraph, context: LayoutContext) =>
	paragraph.size ?? context.base;

/** Stack `blocks` in the column from `x` of `width` on `background` (`RRGGBB`). */
export function layoutBlocks(
	blocks: readonly EmailBlock[],
	x: number,
	width: number,
	background: string,
	context: LayoutContext,
): Slice[] {
	const slices: Slice[] = [];
	let after = 0;
	for (const block of blocks) {
		const gap = Math.max(after, block.spaceBefore ?? 0);
		if (gap > 0 && slices.length) slices.push({ height: gap, ops: [] });
		else if (gap > 0) slices.push({ height: block.spaceBefore ?? 0, ops: [] });
		after = block.spaceAfter ?? 0;
		if (block.kind === 'paragraph') {
			const size = paragraphSize(block, context);
			const items = paragraphItems(block, size, width - block.indent * 22, context);
			slices.push(...paragraphSlices(context.flow, block, items, x, width, size, background));
		} else if (block.kind === 'rule') {
			const thickness = Math.min(Math.max(block.thickness ?? 0.75, 0.25), 20);
			slices.push({
				height: thickness + 6,
				ops: [{ kind: 'rect', x, y: 3, w: width, h: thickness, color: block.color ?? RULE }],
			});
		} else if (block.kind === 'box')
			slices.push(...layoutBox(block.blocks, block.style, x, width, background, context));
		else slices.push(...context.table(block, x, width, background, context));
	}
	if (after > 0) slices.push({ height: after, ops: [] });
	return slices;
}

/** The outer width of a box with `style` in a column of `available` points. */
export function boxWidth(style: EmailBoxStyle, available: number): number {
	const outer = available - (style.marginLeft ?? 0) - (style.marginRight ?? 0);
	const [, padRight = 0, , padLeft = 0] = style.padding ?? [];
	const borders = (style.borders?.[1]?.width ?? 0) + (style.borders?.[3]?.width ?? 0);
	let width = outer;
	const own = style.width;
	if (own)
		width = 'pt' in own ? own.pt + padLeft + padRight + borders : (outer * own.percent) / 100;
	if (style.maxWidth) width = Math.min(width, style.maxWidth + padLeft + padRight + borders);
	return Math.max(Math.min(width, outer), Math.min(outer, 8));
}

/** A box: its content in the box's inner column, framed by its background and borders. */
function layoutBox(
	blocks: readonly EmailBlock[],
	style: EmailBoxStyle,
	x: number,
	width: number,
	background: string,
	context: LayoutContext,
): Slice[] {
	const outer = boxWidth(style, width);
	const free = width - (style.marginLeft ?? 0) - (style.marginRight ?? 0) - outer;
	const left =
		x +
		(style.marginLeft ?? 0) +
		(style.align === 'center' ? free / 2 : style.align === 'right' ? free : 0);
	const [padTop = 0, padRight = 0, padBottom = 0, padLeft = 0] = style.padding ?? [];
	let [top, right, bottom, leftBorder] = style.borders ?? [];
	let fill = context.backgrounds ? style.background : undefined;
	const decorated = Boolean(fill || top || right || bottom || leftBorder);
	const framed = decorated && context.frames < MAX_FRAMED_BOXES;
	if (decorated && !framed) {
		context.unframed = true;
		fill = undefined;
		top = right = bottom = leftBorder = undefined;
	}
	const innerX = left + (leftBorder?.width ?? 0) + padLeft;
	const innerWidth = Math.max(
		outer - (leftBorder?.width ?? 0) - (right?.width ?? 0) - padLeft - padRight,
		4,
	);
	if (framed) context.frames++;
	let content: Slice[];
	try {
		content = layoutBlocks(blocks, innerX, innerWidth, fill ?? background, context);
	} finally {
		if (framed) context.frames--;
	}
	const frame = (height: number, edgeTop: boolean, edgeBottom: boolean): Op[] => {
		const ops: Op[] = [];
		if (fill) ops.push({ kind: 'rect', x: left, y: 0, w: outer, h: height, color: fill });
		if (leftBorder)
			ops.push({
				kind: 'rect',
				x: left,
				y: 0,
				w: leftBorder.width,
				h: height,
				color: leftBorder.color,
			});
		if (right)
			ops.push({
				kind: 'rect',
				x: left + outer - right.width,
				y: 0,
				w: right.width,
				h: height,
				color: right.color,
			});
		if (edgeTop && top)
			ops.push({ kind: 'rect', x: left, y: 0, w: outer, h: top.width, color: top.color });
		if (edgeBottom && bottom)
			ops.push({
				kind: 'rect',
				x: left,
				y: height - bottom.width,
				w: outer,
				h: bottom.width,
				color: bottom.color,
			});
		return ops;
	};
	const head = (top?.width ?? 0) + padTop;
	const foot = (bottom?.width ?? 0) + padBottom;
	const out: Slice[] = [];
	if (head > 0) out.push({ height: head, ops: frame(head, true, false) });
	for (const slice of content)
		out.push(
			framed
				? { height: slice.height, ops: [...frame(slice.height, false, false), ...slice.ops] }
				: slice,
		);
	if (foot > 0) out.push({ height: foot, ops: frame(foot, false, true) });
	return out;
}
