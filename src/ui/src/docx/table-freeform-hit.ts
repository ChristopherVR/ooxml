// Finds the table cells and the place in the text under the pointer for Draw Table and the Eraser,
// in Draft (the editing surface's own `td`) and in Print Layout (the drawn pages).
import { twipsFromPixels } from 'ooxml-core/units';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { unionOf, type Box } from './table-freeform-geometry';
import { slotsOf } from './table-restructure';

const CELL = 'td, .dve-print-cell';
const LINE = '.dve-print-line[data-block-id]';
/** A table drawn this close to the column's edge (0.05 inch) starts at the edge. */
const INDENT_SNAP_TWIPS = 72;

/** A table cell located in the document. */
export interface CellTarget {
	table: ProseMirrorNode;
	tablePos: number;
	nested: boolean;
	/** The cell in the core skeleton: its row and position in that row. */
	row: number;
	index: number;
	/** The cell's position in the table node (its row node and index), for border edits. */
	nodeRow: number;
	nodeColumn: number;
}

/** A cell under the pointer, with where it is drawn (a vertical merge in all its rows). */
export interface CellHit extends CellTarget {
	element: HTMLElement;
	box: Box;
	rtl: boolean;
}

/** The table cell around document position `inside`. */
export function cellTarget(doc: ProseMirrorNode, inside: number): CellTarget | undefined {
	const $pos = doc.resolve(inside);
	for (let depth = $pos.depth; depth >= 2; depth--) {
		const cell = $pos.node(depth);
		if (cell.type.name !== 'tableCell') continue;
		const table = $pos.node(depth - 2);
		if (table.type.name !== 'table') return undefined;
		const slots = slotsOf(table);
		for (let row = 0; row < slots.length; row++) {
			const index = slots[row]?.findIndex((slot) => slot.cell === cell && !slot.offset) ?? -1;
			if (index < 0) continue;
			return {
				table,
				tablePos: $pos.before(depth - 2),
				nested: depth - 3 >= 0 && $pos.node(depth - 3).type.name === 'tableCell',
				row,
				index,
				nodeRow: $pos.index(depth - 2),
				nodeColumn: $pos.index(depth - 1),
			};
		}
		return undefined;
	}
	return undefined;
}

/** The position inside the paragraph with `id`. */
function insideParagraph(doc: ProseMirrorNode, id: string): number | undefined {
	let inside: number | undefined;
	doc.descendants((node, pos) => {
		if (inside !== undefined) return false;
		if (node.type.name === 'paragraph' && node.attrs.id === id) inside = pos + 1;
		return inside === undefined;
	});
	return inside;
}

/** The drawn table a cell belongs to, and every cell of it (nested tables' cells excluded). */
function cellsBeside(element: HTMLElement): HTMLElement[] {
	const container = element.closest<HTMLElement>('table, .dve-print-table');
	return [...(container?.querySelectorAll<HTMLElement>(CELL) ?? [])].filter(
		(cell) => cell.closest('table, .dve-print-table') === container,
	);
}

/** The pieces one cell is drawn in: Print Layout draws a vertical merge once per row. */
const piecesOf = (element: HTMLElement, cells: readonly HTMLElement[]): HTMLElement[] => {
	const origin = element.dataset.mergeOrigin;
	return origin ? cells.filter((cell) => cell.dataset.mergeOrigin === origin) : [element];
};

function locate(
	view: EditorView,
	element: HTMLElement,
	cells: readonly HTMLElement[],
): CellHit | undefined {
	let inside: number | undefined;
	if (element instanceof HTMLTableCellElement && view.dom.contains(element)) {
		try {
			inside = view.posAtDOM(element, 0);
		} catch {
			return undefined;
		}
	} else {
		const id = element.dataset.mergeOrigin ?? element.dataset.tableCellParagraph;
		if (id) inside = insideParagraph(view.state.doc, id);
	}
	const found = inside === undefined ? undefined : cellTarget(view.state.doc, inside);
	return (
		found && {
			...found,
			element,
			box: unionOf(piecesOf(element, cells).map((piece) => piece.getBoundingClientRect())),
			rtl: getComputedStyle(element).direction === 'rtl',
		}
	);
}

/** The table cell under `target`. */
export function hitCell(view: EditorView, target: EventTarget | null): CellHit | undefined {
	const element = target instanceof Element ? target.closest<HTMLElement>(CELL) : null;
	return element ? locate(view, element, cellsBeside(element)) : undefined;
}

/** A cell of a drawn table that is found in the document only when it is needed. */
export interface DrawnCell {
	box: Box;
	hit(): CellHit | undefined;
}

/** Every cell of the drawn table around `hit` (on its page, in Print Layout), merges once. */
export function drawnCells(view: EditorView, hit: CellHit): DrawnCell[] {
	const cells = cellsBeside(hit.element);
	const seen = new Set<string>();
	return cells.flatMap((element) => {
		const origin = element.dataset.mergeOrigin;
		if (origin && seen.has(origin)) return [];
		if (origin) seen.add(origin);
		return [
			{
				box: unionOf(piecesOf(element, cells).map((piece) => piece.getBoundingClientRect())),
				hit: () => {
					const found = locate(view, element, cells);
					return found?.tablePos === hit.tablePos ? found : undefined;
				},
			},
		];
	});
}

/** Where a table drawn from a point goes. */
export interface DrawnPlace {
	/** Before or after the body block there. */
	pos: number;
	/** How far in from the text column's left edge the table was drawn. */
	indentTwips: number;
	/** On-screen pixels per layout pixel (the zoom). */
	scale: number;
}

export const scaleOf = (element: HTMLElement): number =>
	(element.offsetWidth ? element.getBoundingClientRect().width / element.offsetWidth : 1) || 1;

const indentFrom = (x: number, edge: number, scale: number): number => {
	const twips = twipsFromPixels(Math.max(0, x - edge) / scale);
	return twips > INDENT_SNAP_TWIPS ? twips : 0;
};

const topLevel = (doc: ProseMirrorNode, inside: number, after: boolean): number => {
	const $pos = doc.resolve(inside);
	if ($pos.depth < 1) return $pos.pos;
	return after ? $pos.after(1) : $pos.before(1);
};

/** The place in the drawn pages: beside the block whose lines are nearest in the column there. */
function placeOnPage(view: EditorView, canvas: HTMLElement, x: number, y: number) {
	const root = canvas.getRootNode() as Document | ShadowRoot;
	const column = root
		.elementsFromPoint?.(x, y)
		.map((element) =>
			element.matches('.dve-print-column')
				? element
				: (element.closest('.dve-print-column') ??
					(element.matches('.dve-print-page') ? element.querySelector('.dve-print-column') : null)),
		)
		.find((element): element is HTMLElement => element instanceof HTMLElement);
	if (!column) return undefined;
	let best: { id: string; distance: number } | undefined;
	const lines = [...column.querySelectorAll<HTMLElement>(LINE)];
	for (const line of lines) {
		const { top, bottom } = line.getBoundingClientRect();
		const distance = Math.max(top - y, y - bottom, 0);
		const id = line.dataset.blockId;
		if (id && (!best || distance < best.distance)) best = { id, distance };
	}
	const inside = best && insideParagraph(view.state.doc, best.id);
	if (!best || inside === undefined) return undefined;
	const { id } = best;
	const block = unionOf(
		lines.filter((line) => line.dataset.blockId === id).map((line) => line.getBoundingClientRect()),
	);
	const scale = scaleOf(column);
	return {
		pos: topLevel(view.state.doc, inside, y > (block.top + block.bottom) / 2),
		indentTwips: indentFrom(x, column.getBoundingClientRect().left, scale),
		scale,
	};
}

/** Where a new table whose top left corner is drawn at the point (x, y) goes. */
export function placeForTable(
	view: EditorView,
	canvas: HTMLElement,
	x: number,
	y: number,
): DrawnPlace {
	const drawn = placeOnPage(view, canvas, x, y);
	if (drawn) return drawn;
	const bounds = view.dom.getBoundingClientRect();
	const scale = scaleOf(view.dom);
	const found = view.posAtCoords({
		left: Math.min(bounds.right - 1, Math.max(bounds.left + 1, x)),
		top: Math.min(bounds.bottom - 1, Math.max(bounds.top + 1, y)),
	});
	const $pos = view.state.doc.resolve(found?.pos ?? view.state.selection.from);
	const padding = Number.parseFloat(getComputedStyle(view.dom).paddingLeft) || 0;
	const place = {
		indentTwips: indentFrom(x, bounds.left + padding * scale, scale),
		scale,
	};
	if ($pos.depth < 1) return { ...place, pos: $pos.pos };
	const block = view.nodeDOM($pos.before(1));
	const box = block instanceof HTMLElement ? block.getBoundingClientRect() : undefined;
	const after = Boolean(box && y > box.top + box.height / 2);
	return { ...place, pos: after ? $pos.after(1) : $pos.before(1) };
}
