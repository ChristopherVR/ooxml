import type { PrintEditingIndex } from './print-editing-index';

const CELL = '.dve-print-cell';
const ROW = '.dve-print-row';

function rowSibling(row: Element, direction: number): Element | undefined {
	let next = direction < 0 ? row.previousElementSibling : row.nextElementSibling;
	while (next && !next.matches(ROW))
		next = direction < 0 ? next.previousElementSibling : next.nextElementSibling;
	while (next && (next as HTMLElement).dataset.repeated === 'true')
		next = direction < 0 ? next.previousElementSibling : next.nextElementSibling;
	return next ?? undefined;
}

/** The cell under x, including a blank part of a vertical merge. */
function cellAtX(index: PrintEditingIndex, row: Element, x: number) {
	let best: { cell: HTMLElement; distance: number } | undefined;
	for (const cell of row.querySelectorAll<HTMLElement>(`:scope > ${CELL}`)) {
		if (!cell.dataset.mergeOrigin && !index.cellLines(cell).length) continue;
		const rect = cell.getBoundingClientRect();
		const distance = Math.max(rect.left - x, x - rect.right, 0);
		if (!best || distance < best.distance) best = { cell, distance };
	}
	return best?.cell;
}

/** Enter the cell under x from above or below, stepping past our own continuation rows. */
function lineInRow(
	index: PrintEditingIndex,
	row: Element,
	x: number,
	direction: number,
	from?: string,
): HTMLElement | undefined {
	let current: Element | undefined = row;
	while (current) {
		const cell = cellAtX(index, current, x);
		if (!cell) return undefined;
		const owner = cell.dataset.mergeOrigin;
		if (!owner || owner !== from) {
			const lines = owner ? index.mergeLines(owner) : index.cellLines(cell);
			return direction < 0 ? lines.at(-1) : lines[0];
		}
		current = rowSibling(current, direction);
	}
	return undefined;
}

/**
 * Within a cell that holds nested tables the lines of side-by-side nested cells interleave in
 * reading order, so a vertical step picks the nearest line that lies fully above or below, and
 * under `x` among equals.
 */
function nestedStep(
	index: PrintEditingIndex,
	cell: Element,
	line: HTMLElement,
	direction: number,
	x: number,
): HTMLElement | undefined {
	if (!cell.querySelector('[data-nested="true"]')) return undefined;
	const from = line.getBoundingClientRect();
	let best: { line: HTMLElement; dy: number; dx: number } | undefined;
	for (const candidate of index.cellLines(cell)) {
		if (candidate === line || candidate.closest('[data-repeated="true"]')) continue;
		const rect = candidate.getBoundingClientRect();
		const dy = direction < 0 ? from.top - rect.bottom : rect.top - from.bottom;
		if (dy < -1) continue;
		const dx = Math.max(rect.left - x, x - rect.right, 0);
		if (!best || dy < best.dy - 1 || (Math.abs(dy - best.dy) <= 1 && dx < best.dx))
			best = { line: candidate, dy, dx };
	}
	return best?.line;
}

/**
 * The line one step up or down from `line`. Outside tables that is the next rendered line; inside a
 * table it stays in the cell, then moves to the cell of the next row under the same x, and leaves
 * the table past its last or first row. Entering a table lands in the cell under `x`.
 */
export function stepVertical(
	index: PrintEditingIndex,
	line: HTMLElement,
	direction: number,
	x: number,
): HTMLElement {
	const cell = line.closest<HTMLElement>(CELL);
	const owner = cell?.dataset.mergeOrigin;
	let target = index.adjacent(line, direction);
	if (cell) {
		const inside = nestedStep(index, cell, line, direction, x);
		if (inside) return inside;
		if (target !== line && target.closest(CELL) === cell) return target;
		if (owner) {
			const lines = index.mergeLines(owner);
			const at = lines.indexOf(line);
			if (at >= 0 && lines[at + direction]) return lines[at + direction]!;
		}
		const row = cell.closest(ROW);
		const sibling = row && rowSibling(row, direction);
		const found = sibling && lineInRow(index, sibling, x, direction, owner);
		if (found) return found;
		const table = cell.closest('.dve-print-table');
		const lines = table
			? [...table.querySelectorAll<HTMLElement>('.dve-print-line[data-block-id]')].filter(
					(candidate) => index.has(candidate) && !candidate.closest('[data-repeated="true"]'),
				)
			: [line];
		target = index.adjacent((direction < 0 ? lines[0] : lines.at(-1)) ?? line, direction);
	}
	for (
		let next = index.adjacent(target, direction);
		target.closest('[data-repeated="true"]') && next !== target;
		next = index.adjacent(target, direction)
	)
		target = next;
	const row = target.closest(ROW);
	if (row && row !== line.closest(ROW) && !row.contains(line))
		return lineInRow(index, row, x, direction, owner) ?? target;
	return target;
}
