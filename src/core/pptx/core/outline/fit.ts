/**
 * Choosing text sizes. There is no font here to measure with, so widths are the cautious estimate
 * the layout ideas use (`designer/text.ts`): text may get a little more room than it needs, never
 * less. Sizes are points, frames CSS pixels.
 *
 * @module outline/fit
 */
import { lineCount, wordWidth } from '../../designer/text';

export const PX_PER_PT = 4 / 3;
const LINE = 1.2;

export interface TextBlock {
	text: string;
	/** Points. */
	size: number;
	bold?: boolean;
	/** Space before, points. */
	before?: number;
	/** Room for the bullet, px. */
	indent?: number;
	/** Percent of single spacing. */
	leading?: number;
}

/** Height of the paragraphs in `width`, px, or `undefined` when a word is wider than a line. */
export function blocksHeight(blocks: readonly TextBlock[], width: number): number | undefined {
	let height = 0;
	for (const [i, block] of blocks.entries()) {
		const size = block.size * PX_PER_PT;
		const lines = lineCount(block.text, width - (block.indent ?? 0), size, block.bold ?? false);
		if (lines === undefined) return undefined;
		height += lines * size * LINE * ((block.leading ?? 100) / 100);
		if (i) height += (block.before ?? 0) * PX_PER_PT;
	}
	return height;
}

export function textWidth(text: string, size: number, bold = false): number {
	return wordWidth(text, size * PX_PER_PT, bold);
}

/** Width of the longest word, below which a column would break it. */
export function longestWord(text: string, size: number, bold = false): number {
	return Math.max(0, ...text.split(/\s+/u).map((word) => textWidth(word, size, bold)));
}

/** The first of `sizes` at which the text fits, or `undefined` when none does. */
export function fitSize(
	sizes: readonly number[],
	frame: { width: number; height: number },
	blocks: (size: number) => readonly TextBlock[],
): number | undefined {
	return sizes.find((size) => {
		const height = blocksHeight(blocks(size), frame.width);
		return height !== undefined && height <= frame.height;
	});
}

/** `from` down to `to` in steps of 2 points. */
export function stepsDown(from: number, to: number): number[] {
	const sizes: number[] = [];
	for (let size = from; size >= to; size -= 2) sizes.push(size);
	return sizes;
}

/**
 * Groups items of the given heights into as few pages as `limit` allows, filled evenly, so the last
 * page is not left with a single item. Every item has to fit on a page of its own.
 */
export function paginate(heights: readonly number[], limit: number): number[][] {
	const pack = (room: number) => {
		const pages: number[][] = [[]];
		let used = 0;
		for (const [i, height] of heights.entries()) {
			if (used && used + height > room) {
				pages.push([]);
				used = 0;
			}
			pages.at(-1)!.push(i);
			used += height;
		}
		return pages;
	};
	let pages = pack(limit);
	const tallest = Math.max(...heights);
	for (let room = limit - 8; room >= tallest; room -= 8) {
		const even = pack(room);
		if (even.length > pages.length) break;
		pages = even;
	}
	return pages;
}
