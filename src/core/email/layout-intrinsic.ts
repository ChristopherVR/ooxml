// Content widths for table layout: the narrowest a block can be (its widest word or picture)
// and the width it takes unwrapped, memoised per block. And the width a fixed-width layout asks
// for, which the printer scales down to the page as a browser does when printing.

import { fixedGridWidth } from './css-grid';
import type { EmailBlock } from './html-blocks';
import { horizontalFrame } from './html-flow-style';
import { paragraphItems, type LayoutContext } from './layout-blocks';
import { floatOf } from './layout-float';
import { INDENT } from './layout-text';

export { horizontalFrame } from './html-flow-style';

export interface Intrinsic {
	min: number;
	max: number;
}

const memo = new WeakMap<EmailBlock, Intrinsic>();

/** The min and max content widths of `blocks`. */
export function intrinsic(
	blocks: readonly EmailBlock[],
	context: LayoutContext,
	tableWidths: (block: Extract<EmailBlock, { kind: 'table' }>) => Intrinsic,
): Intrinsic {
	let min = 0;
	let max = 0;
	// Floats in a row sit side by side, so their widths add up.
	let floats = 0;
	for (const block of blocks) {
		let found = memo.get(block);
		if (!found) {
			found = blockIntrinsic(block, context, tableWidths);
			memo.set(block, found);
		}
		floats = floatOf(block) ? floats + found.max : 0;
		min = Math.max(min, found.min);
		max = Math.max(max, found.max, floats);
	}
	return { min, max };
}

function blockIntrinsic(
	block: EmailBlock,
	context: LayoutContext,
	tableWidths: (block: Extract<EmailBlock, { kind: 'table' }>) => Intrinsic,
): Intrinsic {
	if (block.kind === 'rule') return { min: 0, max: 0 };
	if (block.kind === 'table') return tableWidths(block);
	if (block.kind === 'box') {
		const inner = intrinsic(block.blocks, context, tableWidths);
		const frame = horizontalFrame(block.style);
		const own = block.style.width;
		if (own && 'pt' in own) {
			const fixed = own.pt + frame;
			return { min: fixed, max: fixed };
		}
		const cap = block.style.maxWidth ? block.style.maxWidth + frame : Infinity;
		return { min: Math.min(inner.min + frame, cap), max: Math.min(inner.max + frame, cap) };
	}
	const size = block.size ?? context.base;
	const indent = block.indent * INDENT;
	let min = 0;
	let max = 0;
	let line = 0;
	for (const item of paragraphItems(block, size, Infinity, context)) {
		if (item.kind === 'atom') {
			min = Math.max(min, item.width);
			line += item.width;
		} else if (item.run.text === '\n') {
			max = Math.max(max, line);
			line = 0;
		} else {
			// Measured word by word, as lines are broken, so a cell given this width needs no more.
			for (const word of item.run.text.match(/\S+\s*|\s+/gu) ?? []) {
				line += context.flow.measure({ ...item.run, text: word });
				const bare = word.trimEnd();
				if (bare) min = Math.max(min, context.flow.measure({ ...item.run, text: bare }));
			}
		}
	}
	max = Math.max(max, line);
	return { min: min + indent, max: max + indent };
}

/** The widest fixed width in `blocks` (tables, boxes and sized pictures), in points; 0 if none. */
export function requiredWidth(blocks: readonly EmailBlock[], depth = 0): number {
	if (depth > 16) return 0;
	let widest = 0;
	let floats = 0;
	for (const block of blocks) {
		let width = 0;
		if (block.kind === 'paragraph') {
			for (const inline of block.inlines)
				if (
					(inline.kind === 'image' || inline.kind === 'drawing') &&
					inline.width &&
					inline.width <= 1600
				)
					width = Math.max(width, inline.width * 0.75 + block.indent * INDENT);
		} else if (block.kind === 'box') {
			const own = block.style.width;
			const inner = own && 'pt' in own ? own.pt : requiredWidth(block.blocks, depth + 1);
			width = inner ? inner + horizontalFrame(block.style) : 0;
		} else if (block.kind === 'table') {
			const own = block.style.width;
			let columns = 0;
			for (const row of block.rows) {
				const { gap = 0 } = block.boxes ?? {};
				const wrap = block.boxes?.wrap ?? block.grid;
				let sum = wrap ? 0 : gap * (row.cells.length - 1);
				for (const cell of row.cells) {
					const fixed = cell.style.width && 'pt' in cell.style.width ? cell.style.width.pt : 0;
					const inner = Math.max(fixed, requiredWidth(cell.blocks, depth + 1));
					const item = inner ? inner + horizontalFrame(cell.style) : 0;
					// The boxes of a wrapping row and the items of a grid need not fit side by side.
					sum = wrap ? Math.max(sum, item) : sum + item;
				}
				columns = Math.max(columns, sum);
			}
			if (block.grid) columns = Math.max(columns, fixedGridWidth(block.grid));
			width = Math.max(own && 'pt' in own ? own.pt : 0, columns);
			if (width) width += horizontalFrame(block.style);
		}
		floats = floatOf(block) ? floats + width : 0;
		widest = Math.max(widest, width, floats);
	}
	return Math.min(widest, 1200);
}
