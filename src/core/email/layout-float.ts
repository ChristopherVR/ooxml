// Floats in a column: a floated box, table or picture sits at the left or right edge and the
// blocks after it flow in the narrower column beside it, a paragraph line by line, until they
// pass its bottom; floats on one side line up while they fit. The floats and what flows beside
// them become one slice, as tall as the taller of the two, so nothing printed below can overlap
// a float. `clear` and a column too narrow to hold text start below the floats.

import type { EmailBlock } from './html-blocks';
import { stackSlices, type Op, type Slice } from './layout-ops';

export type FloatSide = 'left' | 'right';

/** The narrowest column content flows in beside floats, in points; narrower, it goes below. */
const MIN_BESIDE = 36;
/** Rounds of re-breaking a paragraph to find how many of its lines sit beside a float. */
const MAX_PASSES = 8;

/** The side a block floats to, if it floats. */
export const floatOf = (block: EmailBlock): FloatSide | undefined =>
	block.kind === 'box' || block.kind === 'table' ? block.style.float : undefined;

/** A floated block as laid out in its own column: no float, and a percentage width spent. */
export function unfloated(block: EmailBlock): EmailBlock {
	if (block.kind !== 'box' && block.kind !== 'table') return block;
	const { float: _float, width, ...style } = block.style;
	return { ...block, style: width && 'pt' in width ? { ...style, width } : style };
}

/**
 * The outer width of a floated block in a column `width` wide with `room` points beside the
 * floats there: a percentage of the column, or shrink-to-fit (its widest content, `max`).
 */
export function floatWidth(block: EmailBlock, width: number, room: number, max: number): number {
	if ((block.kind === 'box' || block.kind === 'table') && block.style.width) {
		const own = block.style.width;
		if ('percent' in own) {
			const margins = (block.style.marginLeft ?? 0) + (block.style.marginRight ?? 0);
			return Math.min(width, margins + ((width - margins) * own.percent) / 100);
		}
	}
	return Math.max(Math.min(room, max), 1);
}

export class FloatBand {
	#left = 0;
	#right = 0;
	#height = 0;
	#used = 0;
	readonly #ops: Op[] = [];
	readonly #beside: Slice[] = [];
	constructor(
		readonly x: number,
		readonly width: number,
	) {}
	/** The room left for another float. */
	get room(): number {
		return this.width - this.#left - this.#right;
	}
	/** Whether a float `width` wide goes beside the floats here (nothing flows beside them yet). */
	fits(width: number): boolean {
		return !this.#beside.length && width <= this.room + 0.5;
	}
	/** The left edge of a float `width` wide on `side`. */
	xFor(side: FloatSide, width: number): number {
		return side === 'left' ? this.x + this.#left : this.x + this.width - this.#right - width;
	}
	/** Place a float laid out at `xFor(side, width)`, stacked into one slice. */
	add(side: FloatSide, width: number, laid: Slice): void {
		if (side === 'left') this.#left += width;
		else this.#right += width;
		this.#height = Math.max(this.#height, laid.height);
		this.#ops.push(...laid.ops);
	}
	/** The column beside the floats. */
	get column(): { x: number; width: number } {
		return { x: this.x + this.#left, width: this.width - this.#left - this.#right };
	}
	/** The height beside the floats not yet flowed into. */
	get remaining(): number {
		return this.#height - this.#used;
	}
	/** Whether content still flows beside the floats. */
	get open(): boolean {
		return this.remaining > 0.01 && this.column.width >= MIN_BESIDE;
	}
	take(slices: readonly Slice[]): void {
		for (const slice of slices) {
			this.#beside.push(slice);
			this.#used += slice.height;
		}
	}
	/** The floats and what flowed beside them, as one slice. */
	close(): Slice {
		const content = stackSlices(this.#beside);
		return {
			height: Math.max(this.#height, content.height),
			ops: [...this.#ops, ...content.ops],
		};
	}
}

/**
 * A paragraph broken with its first lines beside the floats: `layout(n)` lays it out with `n`
 * narrow lines. Returns the slices and how many of them sit beside the floats (at most `n`).
 */
export function besideLines(
	layout: (narrow: number) => Slice[],
	remaining: number,
	lineHeight: number,
): { slices: Slice[]; beside: number } {
	let narrow = Math.min(Math.max(1, Math.ceil(remaining / lineHeight)), 10_000);
	let slices = layout(narrow);
	for (let pass = 0; pass < MAX_PASSES; pass++) {
		let needed = 0;
		let height = 0;
		while (needed < slices.length && height < remaining - 0.01) height += slices[needed++]!.height;
		// Every line counted is narrow, and they reach the floats' bottom or end the paragraph.
		if (needed <= narrow && (needed === narrow || needed === slices.length))
			return { slices, beside: needed };
		narrow = needed;
		slices = layout(narrow);
	}
	return { slices, beside: Math.min(narrow, slices.length) };
}
