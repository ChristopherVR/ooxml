// Where the items of a grid go: those with their lines first, then the rest in order, each after
// the one before it, as CSS places them. Nothing looks back, so the work grows with the items and
// the rows they take. An item for which there is no room of its own (it is set over another, or is
// past the last row kept) joins the content of one that has.

import { MAX_GRID_COLUMNS, type EmailGridLines } from './css-grid';
import type { EmailBlock, EmailTableCell } from './html-blocks';

export interface PlacedItem {
	cell: EmailTableCell;
	/** From 0. */
	row: number;
	column: number;
	rowSpan: number;
	colSpan: number;
	/** Items set over this one, printed after its content. */
	over: EmailTableCell[];
}

/** The rows of a grid kept, whatever its items ask for. */
export const MAX_PLACED_ROWS = 5000;

/** A start from 0, unless the item goes where there is room, and the tracks it takes. */
interface Extent {
	start?: number;
	span: number;
}

/** The extent lines ask for in a grid whose tracks name `named` of them. */
function resolve({ start, end, span = 1 }: EmailGridLines, named: number): Extent {
	const from = (line: number) => Math.max(line > 0 ? line - 1 : named + 1 + line, 0);
	if (start !== undefined && end !== undefined) {
		const [a, b] = [from(start), from(end)];
		return { start: Math.min(a, b), span: Math.max(Math.abs(b - a), 1) };
	}
	if (start !== undefined) return { start: from(start), span };
	if (end !== undefined) {
		const first = Math.max(from(end) - span, 0);
		return { start: first, span: Math.max(from(end) - first, 1) };
	}
	return { span };
}

/** The cells taken, two numbers for each line of up to 50 cells. */
class Taken {
	readonly #bits: number[] = [];
	static mask(at: number, span: number, half: number): number {
		const from = Math.max(at - half * 25, 0);
		const to = Math.min(at + span - half * 25, 25);
		return to > from ? ((1 << (to - from)) - 1) << from : 0;
	}
	/** The cells taken in any of `span` lines from `line`. */
	in(line: number, span: number): [number, number] {
		let low = 0;
		let high = 0;
		for (let at = line; at < Math.min(line + span, this.#bits.length / 2); at++) {
			low |= this.#bits[at * 2]!;
			high |= this.#bits[at * 2 + 1]!;
		}
		return [low, high];
	}
	/** The first place from `at` for `span` free cells in a line `count` wide, or -1. */
	static room([low, high]: [number, number], at: number, span: number, count: number): number {
		for (let to = at; to + span <= count; to++)
			if (!(low & Taken.mask(to, span, 0)) && !(high & Taken.mask(to, span, 1))) return to;
		return -1;
	}
	take(line: number, lines: number, at: number, span: number): void {
		while (this.#bits.length < (line + lines) * 2) this.#bits.push(0);
		for (let own = line; own < line + lines; own++) {
			this.#bits[own * 2]! |= Taken.mask(at, span, 0);
			this.#bits[own * 2 + 1]! |= Taken.mask(at, span, 1);
		}
	}
}

/**
 * Place `cells` in a grid whose tracks name `columns` and `rows`; `down` fills columns first.
 * Lines past the last column or row make more of them.
 */
export function placeItems(
	cells: readonly EmailTableCell[],
	columns: number,
	rows: number,
	down = false,
): PlacedItem[] {
	// "Across" is the direction items fill first: along a row, or with `down` along a column.
	const limits = down
		? { across: MAX_GRID_COLUMNS, along: MAX_GRID_COLUMNS }
		: { across: MAX_GRID_COLUMNS, along: MAX_PLACED_ROWS };
	const named = down ? { across: rows, along: columns } : { across: columns, along: rows };
	const clamp = (place: Extent, most: number): Extent => {
		if (place.start === undefined) return { span: Math.min(place.span, most) };
		const start = Math.min(place.start, most - 1);
		return { start, span: Math.min(place.span, most - start) };
	};
	const items = cells.map((cell) => {
		const { column = {}, row = {} } = cell.place ?? {};
		const [across, along] = down ? [row, column] : [column, row];
		return {
			cell,
			across: clamp(resolve(across, named.across), limits.across),
			along: clamp(resolve(along, named.along), limits.along),
		};
	});
	let count = Math.min(Math.max(named.across, 1), limits.across);
	for (const { across } of items) count = Math.max(count, (across.start ?? 0) + across.span);
	const taken = new Taken();
	const placed: (PlacedItem | undefined)[] = items.map(() => undefined);
	const origins = new Map<number, PlacedItem>();
	const put = (index: number, line: number, at: number) => {
		const { cell, across, along } = items[index]!;
		taken.take(line, along.span, at, across.span);
		const own = down
			? { row: at, column: line, rowSpan: across.span, colSpan: along.span }
			: { row: line, column: at, rowSpan: along.span, colSpan: across.span };
		origins.set(line * 64 + at, (placed[index] = { cell, ...own, over: [] }));
	};
	/** Items without a place of their own, by the cell they start at where that is known. */
	const over: { index: number; origin?: number }[] = [];
	// Items on lines of their own come first: both lines, then those that only name their row.
	for (const both of [true, false])
		items.forEach(({ across, along }, index) => {
			if (along.start === undefined || (across.start !== undefined) !== both) return;
			const used = taken.in(along.start, along.span);
			const at = Taken.room(
				used,
				across.start ?? 0,
				across.span,
				both ? across.start! + across.span : limits.across,
			);
			if (at < 0) {
				over.push({ index, origin: along.start * 64 + (across.start ?? 0) });
				return;
			}
			put(index, along.start, at);
			count = Math.max(count, at + across.span);
		});
	let line = 0;
	let next = 0;
	items.forEach(({ across, along }, index) => {
		if (along.start !== undefined) return;
		if (across.start !== undefined && across.start < next) line++;
		next = across.start ?? next;
		for (; line + along.span <= limits.along; line++, next = across.start ?? 0) {
			const most = across.start === undefined ? count : across.start + across.span;
			const at = Taken.room(taken.in(line, along.span), next, across.span, most);
			if (at < 0) continue;
			put(index, line, at);
			next = at + across.span;
			return;
		}
		over.push({ index });
	});
	const found = placed.filter((item) => item !== undefined);
	for (const { index, origin } of over) {
		let owner = origin === undefined ? undefined : origins.get(origin);
		// Under the item before it, which the message most likely set it over.
		for (let at = index - 1; !owner && at >= 0; at--) owner = placed[at];
		(owner ?? found.at(-1) ?? found[0])?.over.push(items[index]!.cell);
	}
	return found;
}

/** An item of a grid as a block of its own, for one that stands under another. */
export function itemBlocks({ blocks, style, height }: EmailTableCell): EmailBlock[] {
	const own = { ...style, ...(height && { height }) };
	return Object.keys(own).length ? [{ kind: 'box', blocks, style: own }] : blocks;
}
