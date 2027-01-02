// Blocks stacked in a column: paragraphs (`layout-text`), rules, decorated boxes and tables
// (`layout-table`), with collapsed vertical margins. A box paints its background and borders
// beside every slice of its content, so a long box still breaks across pages.

import type { PdfImageResource } from '../pdf/write/index';
import type { EmailBlock, EmailBoxStyle, EmailInline, EmailParagraph } from './html-blocks';
import { frameOps, resolveBackdrop, type Frame } from './layout-frame';
import { besideLines, FloatBand, floatOf, floatWidth, unfloated } from './layout-float';
import { stackSlices, type Run, type Slice } from './layout-ops';
import { INDENT, paragraphSlices, type Item, type TextMeasure } from './layout-text';
import type { EmailDrawing } from './svg-drawing';

export interface LayoutContext {
	flow: TextMeasure & { family(run: Pick<Run, 'family' | 'monospace'>): string };
	/** The body font size. */
	base: number;
	pictures: { resolve(src: string): PdfImageResource | undefined };
	/** The drawings of the body that could be read. */
	drawings: ReadonlyMap<EmailInline, EmailDrawing>;
	/** Paint background colours; when false, text is still kept legible on white. */
	backgrounds: boolean;
	/** The tallest a picture may be, in layout points (a page). */
	maxImageHeight: number;
	/** Framed boxes around the content being laid out (they repeat their frame on every line). */
	frames: number;
	/** Set when boxes nested past `MAX_FRAMED_BOXES` lost their backgrounds and borders. */
	unframed: boolean;
	/** The narrowest and widest a block can be laid out, margins included (for floats). */
	intrinsic(block: EmailBlock): { min: number; max: number };
	/** The layout of grids, for a body that has one. */
	grid?: typeof import('./grid-layout') | undefined;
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
		} else if (inline.kind === 'drawing') items.push(...drawingItems(inline, size, width, context));
		else items.push(...pictureItems(inline, size, width, context));
	}
	return items;
}

/** A drawing at its size, else the width of the line at its ratio, else 300 by 150 pixels. */
function drawingItems(
	inline: Extract<EmailInline, { kind: 'drawing' }>,
	size: number,
	width: number,
	context: LayoutContext,
): Item[] {
	const drawing = context.drawings.get(inline);
	if (!drawing)
		return inline.alt
			? [{ kind: 'text', run: { text: `[${inline.alt}]`, size, italic: true } }]
			: [];
	const { ratio } = inline;
	const percent = inline.percent ?? (ratio && !inline.width && !inline.height ? 100 : undefined);
	let w = inline.width && inline.width * 0.75;
	const h = inline.height && inline.height * 0.75;
	// While a column is measured by its content, a share of its width is unknown.
	if (percent && Number.isFinite(width)) w = (width * percent) / 100;
	w ??= h && ratio ? h * ratio : 225;
	const tall = h ?? (ratio ? w / ratio : 112.5);
	const fit = Math.min(1, width / w, context.maxImageHeight / tall);
	if (!(w * fit > 0 && tall * fit > 0)) return [];
	return [{ kind: 'atom', width: w * fit, height: tall * fit, drawing }];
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
	let band: FloatBand | undefined;
	let after = 0;
	const close = () => {
		if (band) slices.push(band.close());
		band = undefined;
	};
	/** Slices beside the floats while they last, then in the column. */
	const add = (own: readonly Slice[]) => {
		if (!band) slices.push(...own);
		else {
			band.take(own);
			if (!band.open) close();
		}
	};
	/** Set when a float took the margin above the block after it, so the float sits below it. */
	let spaced = false;
	for (const [index, block] of blocks.entries()) {
		const side = floatOf(block);
		if (side) {
			if (!band && !spaced) {
				const next = blocks.slice(index + 1, index + 64).find((item) => !floatOf(item));
				const gap = Math.max(after, next?.spaceBefore ?? 0);
				if (gap > 0) slices.push({ height: gap, ops: [] });
				after = 0;
				spaced = true;
			}
			const max = context.intrinsic(block).max;
			let wanted = floatWidth(block, width, band?.room ?? width, max);
			if (band && !band.fits(wanted)) {
				close();
				wanted = floatWidth(block, width, width, max);
			}
			band ??= new FloatBand(x, width);
			const floatWide = Math.min(wanted, band.room);
			const left = band.xFor(side, floatWide);
			const laid = layoutBlocks([unfloated(block)], left, floatWide, background, context);
			band.add(side, floatWide, stackSlices(laid));
			continue;
		}
		if (band && (block.clear || !band.open)) close();
		const gap = spaced ? 0 : Math.max(after, block.spaceBefore ?? 0);
		spaced = false;
		if (gap > 0) add([{ height: gap, ops: [] }]);
		after = block.spaceAfter ?? 0;
		if (block.kind === 'paragraph' && band) {
			const column = band.column;
			const size = paragraphSize(block, context);
			const items = paragraphItems(block, size, column.width - block.indent * INDENT, context);
			const narrow = (lines: number) =>
				paragraphSlices(context.flow, block, items, x, width, size, background, {
					lines,
					...column,
				});
			const laid = besideLines(narrow, band.remaining, size * 1.25);
			band.take(laid.slices.slice(0, laid.beside));
			if (laid.beside < laid.slices.length || !band.open) close();
			slices.push(...laid.slices.slice(laid.beside));
			continue;
		}
		const column = band?.column ?? { x, width };
		add(layoutBlock(block, column.x, column.width, background, context));
	}
	close();
	if (after > 0) slices.push({ height: after, ops: [] });
	return slices;
}

/** One block that does not float, in the column from `x` of `width`. */
function layoutBlock(
	block: EmailBlock,
	x: number,
	width: number,
	background: string,
	context: LayoutContext,
): Slice[] {
	if (block.kind === 'paragraph') {
		const size = paragraphSize(block, context);
		const items = paragraphItems(block, size, width - block.indent * INDENT, context);
		return paragraphSlices(context.flow, block, items, x, width, size, background);
	}
	if (block.kind === 'rule') {
		const thickness = Math.min(Math.max(block.thickness ?? 0.75, 0.25), 20);
		return [
			{
				height: thickness + 6,
				ops: [{ kind: 'rect', x, y: 3, w: width, h: thickness, color: block.color ?? RULE }],
			},
		];
	}
	if (block.kind === 'box')
		return layoutBox(block.blocks, block.style, x, width, background, context);
	return context.table(block, x, width, background, context);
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
	let backdrop = resolveBackdrop(style.backgroundImage, context);
	const decorated = Boolean(fill || backdrop || top || right || bottom || leftBorder);
	const framed = decorated && context.frames < MAX_FRAMED_BOXES;
	if (decorated && !framed) {
		context.unframed = true;
		fill = undefined;
		backdrop = undefined;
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
	const filled = content.reduce((sum, slice) => sum + slice.height, 0);
	if (style.height && style.height > filled)
		content.push({ height: style.height - filled, ops: [] });
	const frame: Frame = { left, outer, fill, backdrop, borders: [top, right, bottom, leftBorder] };
	const head = (top?.width ?? 0) + padTop;
	const foot = (bottom?.width ?? 0) + padBottom;
	const total = head + content.reduce((sum, slice) => sum + slice.height, 0) + foot;
	const out: Slice[] = [];
	if (head > 0) out.push({ height: head, ops: frameOps(frame, 0, head, total) });
	let from = head;
	for (const slice of content) {
		out.push(
			framed
				? {
						height: slice.height,
						ops: [...frameOps(frame, from, slice.height, total), ...slice.ops],
					}
				: slice,
		);
		from += slice.height;
	}
	if (foot > 0) out.push({ height: foot, ops: frameOps(frame, total - foot, foot, total) });
	return out;
}
