// The frame of a box or table as it is painted beside each slice of its content: the background
// colour, the background picture (a `cid:` or `data:` picture, placed, sized and repeated as
// CSS says) and the borders, solid, dashed, dotted or double.

import type { PdfImageResource } from '../pdf/write/index';
import type { EmailBackgroundImage, EmailBorder, Sides } from './html-blocks';
import type { Op } from './layout-ops';

export type Borders = Sides<EmailBorder | undefined>;

/** A background picture with the image it resolved to. */
export interface Backdrop {
	image: EmailBackgroundImage;
	resource: PdfImageResource;
}

export interface Area {
	x: number;
	y: number;
	w: number;
	h: number;
}

/** The smallest tile drawn, in points; a smaller one would cost a reader millions of tiles. */
const MIN_TILE = 1;
/** The most tiles one background picture is repeated into. */
export const MAX_TILES = 10_000;

/** The rectangle of a border edge, with how it is drawn when it is not solid. */
export function borderRect(
	border: EmailBorder,
	area: Area,
	vertical: boolean,
): Extract<Op, { kind: 'rect' }> {
	const op: Extract<Op, { kind: 'rect' }> = { kind: 'rect', ...area, color: border.color };
	// A double border thinner than three pixels has no room for its gap and is drawn solid.
	const style = border.style === 'double' && border.width < 2.25 ? 'solid' : border.style;
	if (style !== 'solid') op.border = { style, vertical };
	return op;
}

/** The background picture `resolve` gives, when backgrounds are printed. */
export function resolveBackdrop(
	image: EmailBackgroundImage | undefined,
	context: {
		backgrounds: boolean;
		pictures: { resolve(src: string): PdfImageResource | undefined };
	},
): Backdrop | undefined {
	if (!image || !context.backgrounds) return undefined;
	const resource = context.pictures.resolve(image.src);
	return resource ? { image, resource } : undefined;
}

const along = (value: { pt: number } | { percent: number }, room: number) =>
	'pt' in value ? value.pt : (room * value.percent) / 100;

/**
 * The picture of `backdrop` over `area` (the padding box, in the slice's space), clipped to the
 * slice rows from `top` to `bottom`; `undefined` when nothing of it shows there.
 */
export function backdropOp(
	backdrop: Backdrop,
	area: Area,
	top: number,
	bottom: number,
): Op | undefined {
	const { image, resource } = backdrop;
	const natural = { w: resource.width * 0.75, h: resource.height * 0.75 };
	if (!(area.w > 0 && area.h > 0 && natural.w > 0 && natural.h > 0)) return undefined;
	let w = natural.w;
	let h = natural.h;
	const size = image.size;
	if (size === 'cover' || size === 'contain') {
		const pick = size === 'cover' ? Math.max : Math.min;
		const scale = pick(area.w / natural.w, area.h / natural.h);
		w = natural.w * scale;
		h = natural.h * scale;
	} else if (size) {
		const [width, height] = size;
		if (width) w = along(width, area.w);
		if (height) h = along(height, area.h);
		if (width && !height) h = (w * natural.h) / natural.w;
		if (height && !width) w = (h * natural.w) / natural.h;
	}
	// A tiny tile repeated over a large box costs a reader one draw per tile: past the bound the
	// tile is drawn larger, keeping its shape.
	if (image.repeat !== 'no-repeat') {
		const across = image.repeat === 'repeat-y' ? 1 : area.w / w;
		const down = image.repeat === 'repeat-x' ? 1 : area.h / h;
		const grow = Math.sqrt((across * down) / MAX_TILES);
		if (grow > 1) {
			w *= grow;
			h *= grow;
		}
	}
	if (!(w >= MIN_TILE && h >= MIN_TILE && w < 1e5 && h < 1e5)) return undefined;
	const [px, py] = image.position ?? [{ percent: 0 }, { percent: 0 }];
	const tileX = area.x + ('pt' in px ? px.pt : ((area.w - w) * px.percent) / 100);
	const tileY = area.y + ('pt' in py ? py.pt : ((area.h - h) * py.percent) / 100);
	let x0 = area.x;
	let x1 = area.x + area.w;
	let y0 = Math.max(area.y, top);
	let y1 = Math.min(area.y + area.h, bottom);
	const repeat = image.repeat;
	if (repeat === 'no-repeat' || repeat === 'repeat-y') {
		x0 = Math.max(x0, tileX);
		x1 = Math.min(x1, tileX + w);
	}
	if (repeat === 'no-repeat' || repeat === 'repeat-x') {
		y0 = Math.max(y0, tileY);
		y1 = Math.min(y1, tileY + h);
	}
	if (!(x1 - x0 > 0.01 && y1 - y0 > 0.01)) return undefined;
	return {
		kind: 'backdrop',
		x: x0,
		y: y0,
		w: x1 - x0,
		h: y1 - y0,
		resource,
		tile: { x: tileX, y: tileY, w, h },
		repeat: repeat !== 'no-repeat',
	};
}

export interface Frame {
	/** The border box: its left edge and outer width. */
	left: number;
	outer: number;
	fill?: string | undefined;
	borders: Borders;
	backdrop?: Backdrop | undefined;
}

/**
 * What `frame` paints beside the part of its box from `from` to `from + height`, of a box
 * `total` points tall, in that slice's space: the borders, background and picture that reach it.
 */
export function frameOps(frame: Frame, from: number, height: number, total: number): Op[] {
	const { left, outer, fill, backdrop } = frame;
	const [top, right, bottom, leftBorder] = frame.borders;
	const ops: Op[] = [];
	const boxTop = -from;
	const visible = (y: number, h: number) => y < height - 0.001 && y + h > 0.001;
	const clipped = (area: Area): Area => {
		const y0 = Math.max(area.y, 0);
		const y1 = Math.min(area.y + area.h, height);
		return { ...area, y: y0, h: y1 - y0 };
	};
	if (fill) ops.push({ kind: 'rect', x: left, y: 0, w: outer, h: height, color: fill });
	if (backdrop) {
		const inset = { top: top?.width ?? 0, left: leftBorder?.width ?? 0 };
		const area = {
			x: left + inset.left,
			y: boxTop + inset.top,
			w: outer - inset.left - (right?.width ?? 0),
			h: total - inset.top - (bottom?.width ?? 0),
		};
		const op = backdropOp(backdrop, area, 0, height);
		if (op) ops.push(op);
	}
	if (leftBorder)
		ops.push(borderRect(leftBorder, { x: left, y: 0, w: leftBorder.width, h: height }, true));
	if (right)
		ops.push(
			borderRect(right, { x: left + outer - right.width, y: 0, w: right.width, h: height }, true),
		);
	if (top && visible(boxTop, top.width))
		ops.push(borderRect(top, clipped({ x: left, y: boxTop, w: outer, h: top.width }), false));
	const bottomY = boxTop + total - (bottom?.width ?? 0);
	if (bottom && visible(bottomY, bottom.width))
		ops.push(
			borderRect(bottom, clipped({ x: left, y: bottomY, w: outer, h: bottom.width }), false),
		);
	return ops;
}
