// Table Layout > Draw Table and Eraser: the pointer tools. A drag in the body draws a one-cell
// table; a drag inside a table draws a line that splits the cells it runs through; the Eraser
// merges the cells beside the line it touches or is dragged along (ooxml-core/docx table-draw and
// table-erase have the grid rules). Each edit replaces the table through the merge-aware table path
// in one undo step. Loaded when either tool is chosen.
import { DEFAULT_TABLE_BORDERS, type Table } from 'ooxml-core/docx';
import {
	DEFAULT_TABLE_LOOK,
	RESTRUCTURE_TABLE_META,
	drawTableLine,
	drawnTableBox,
	eraseTableEdges,
	type DrawCellRef,
	type ErasedEdge,
} from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import { translate, type LocalizationKey } from './localization';
import { schema } from './schema';
import { applyEdits, type CellSide } from './table-border-commands';
import { paragraphIdFactory } from './table-commands';
import { dispatchTableEdit } from './table-edit-transaction';
import {
	boxesCrossed,
	lineOfDrag,
	nearestSide,
	sidesAlong,
	type BoxSide,
} from './table-freeform-geometry';
import {
	drawnCells,
	hitCell,
	placeForTable,
	type CellHit,
	type CellTarget,
} from './table-freeform-hit';
import { nodeFromResult, skeletonOf } from './table-restructure';
import { freeformTableReason } from './table-tab-context';

/**
 * Removes outer border lines of a table, which no neighbouring cell shares (the Eraser). Works on a
 * table with merged cells too; `row` and `column` count the cells the table shows.
 */
function eraseOuterBorders(
	view: EditorView,
	tablePos: number,
	edges: readonly { row: number; column: number; side: CellSide }[],
): boolean {
	const table = view.state.doc.nodeAt(tablePos);
	if (
		!view.editable ||
		table?.type.name !== 'table' ||
		!edges.length ||
		edges.some(({ row, column }) => !table.maybeChild(row)?.maybeChild(column))
	)
		return false;
	// No rows and columns: an outer edge has no cell on its other side to change with it.
	const ctx = {
		tablePos,
		rows: 0,
		columns: 0,
		rect: { top: 0, bottom: 0, left: 0, right: 0 },
		cells: [],
	};
	return applyEdits(
		view,
		ctx,
		edges.map((edge) => ({ ...edge, pen: null })),
	);
}

export type FreeformMode = 'draw' | 'erase';

/** Drags shorter than this (CSS pixels) are clicks: they draw nothing. */
const MIN_DRAG_PX = 6;
/** How far from the Eraser's path (CSS pixels) a line may lie. */
const ERASE_REACH_PX = 5;

function replaceTable(
	view: EditorView,
	hit: Pick<CellTarget, 'table' | 'tablePos' | 'nested'>,
	result: Table,
): boolean {
	const replacement = nodeFromResult(hit.table, result, hit.nested);
	if (!replacement) return false;
	const tr = view.state.tr.replaceWith(
		hit.tablePos,
		hit.tablePos + hit.table.nodeSize,
		replacement,
	);
	tr.setMeta(RESTRUCTURE_TABLE_META, true);
	tr.setSelection(Selection.near(tr.doc.resolve(hit.tablePos + 1), 1));
	dispatchTableEdit(view, tr);
	return true;
}

/**
 * Draws a line across a cell and the cells `through` which it runs on: `fraction` of the way across
 * the first one (a vertical line) or down it (a horizontal one), in logical order. False when the
 * line cannot split any of them there.
 */
export function drawLineInCell(
	view: EditorView,
	target: CellTarget,
	orientation: 'vertical' | 'horizontal',
	fraction: number,
	defaultWidthTwips?: number,
	through: readonly DrawCellRef[] = [],
): boolean {
	const result = drawTableLine(
		skeletonOf(target.table),
		{ orientation, row: target.row, index: target.index, fraction, through },
		paragraphIdFactory(view),
		defaultWidthTwips ? { defaultWidthTwips } : {},
	);
	return Boolean(result && replaceTable(view, target, result));
}

/** A side of a table cell the Eraser touched. */
export interface ErasedSide {
	target: CellTarget;
	side: CellSide;
	fraction?: number;
}

/**
 * Erases cell sides of one table in one step: merges the cells beside each inner line, or, when
 * only outer lines were touched, removes their borders. Returns the reason when nothing changed.
 */
export function eraseCellSides(
	view: EditorView,
	sides: readonly ErasedSide[],
): LocalizationKey | undefined {
	const target = sides[0]?.target;
	if (!target) return undefined;
	const edges = sides.map(({ target: { row, index }, side, fraction = 0.5 }): ErasedEdge => ({
		row,
		index,
		side,
		fraction,
	}));
	const outcome = eraseTableEdges(skeletonOf(target.table), edges, paragraphIdFactory(view));
	if (outcome.kind === 'merged')
		return replaceTable(view, target, outcome.table) ? undefined : 'tableTab.eraseRefused';
	if (outcome.kind === 'refused') return 'tableTab.eraseRefused';
	const outer = new Set(outcome.edges);
	const borders = sides
		.filter((_, i) => outer.has(edges[i]!))
		.map(({ target: { nodeRow, nodeColumn }, side }) => ({
			row: nodeRow,
			column: nodeColumn,
			side,
		}));
	return eraseOuterBorders(view, target.tablePos, borders)
		? undefined
		: 'tableTab.eraseOuterRefused';
}

/** `eraseCellSides` for one side of one cell. */
export const eraseCellSide = (
	view: EditorView,
	target: CellTarget,
	side: CellSide,
	fraction = 0.5,
): LocalizationKey | undefined => eraseCellSides(view, [{ target, side, fraction }]);

/**
 * Inserts the one-cell table a drawn rectangle makes at `pos`, `indentTwips` in from the text
 * column's edge; false when it is too small.
 */
export function insertDrawnTable(
	view: EditorView,
	pos: number,
	widthTwips: number,
	heightTwips: number,
	indentTwips = 0,
): boolean {
	const table = drawnTable(view, widthTwips, heightTwips, indentTwips);
	if (!table) return false;
	const tr = view.state.tr.insert(pos, table);
	// Word keeps a paragraph after every table; one drawn at the end of the body gets one.
	const after = pos + table.nodeSize;
	if (after >= tr.doc.content.size)
		tr.insert(after, schema.nodes.paragraph.create({ id: paragraphIdFactory(view)() }));
	tr.setSelection(Selection.near(tr.doc.resolve(pos + 1), 1));
	dispatchTableEdit(view, tr.scrollIntoView());
	return true;
}

function drawnTable(
	view: EditorView,
	width: number,
	height: number,
	indentTwips: number,
): ProseMirrorNode | undefined {
	const box = drawnTableBox(width, height);
	if (!box) return undefined;
	const newId = paragraphIdFactory(view);
	const properties = { heightTwips: box.heightTwips, heightRule: 'atLeast' };
	const cell = schema.nodes.tableCell.create(
		{ widthTwips: box.widthTwips },
		schema.nodes.paragraph.create({ id: newId() }),
	);
	return schema.nodes.table.create(
		{
			id: `${newId()}-table`,
			borders: JSON.stringify(DEFAULT_TABLE_BORDERS),
			tablePropertiesKnown: true,
			tableLook: DEFAULT_TABLE_LOOK,
			tableLayout: 'fixed',
			grid: JSON.stringify([box.widthTwips]),
			widthTwips: box.widthTwips,
			...(indentTwips > 0 ? { indentTwips } : {}),
		},
		schema.nodes.tableRow.create({ heightPx: box.heightTwips / 15, properties }, cell),
	);
}

/** The logical side of a cell drawn on `side` of the screen: a right-to-left table is mirrored. */
const logicalSide = (hit: CellHit, side: BoxSide): CellSide => {
	if (!hit.rtl || side === 'top' || side === 'bottom') return side;
	return side === 'left' ? 'right' : 'left';
};

/** The cell sides an Eraser click at (x, y) touches: the nearest one of the cell there. */
function touchedSide(hit: CellHit, x: number, y: number): ErasedSide & { distance: number } {
	const { box } = hit;
	const { side, distance } = nearestSide(box, x, y);
	const across = (x - box.left) / (box.right - box.left || 1);
	const down = (y - box.top) / (box.bottom - box.top || 1);
	const fraction = side === 'left' || side === 'right' ? down : hit.rtl ? 1 - across : across;
	return { target: hit, side: logicalSide(hit, side), fraction, distance };
}

/** The start and length of a preview line that covers its first cell and the drag. */
const spanOf = (from: number, to: number, low: number, high: number): [number, number] => {
	const start = Math.min(from, low);
	return [start, Math.max(to, high) - start];
};

/** Attaches the Draw Table or Eraser pointer tool to the canvas until `signal` aborts. */
export function startFreeformTable(
	core: EditorCore,
	canvas: HTMLElement,
	mode: FreeformMode,
	signal: AbortSignal,
): void {
	const preview = document.createElement('div');
	preview.className = 'dve-table-draw-preview';
	preview.hidden = true;
	const status = document.createElement('div');
	status.className = 'dve-table-draw-status';
	status.setAttribute('role', 'status');
	canvas.append(preview, status);
	signal.addEventListener('abort', () => {
		preview.remove();
		status.remove();
	});
	const say = (key: LocalizationKey | undefined) => {
		status.textContent = key ? translate(core.locale, key) : '';
	};
	let start: { x: number; y: number; hit: CellHit | undefined } | undefined;

	const showPreview = (x: number, y: number) => {
		if (!start) return;
		let left = Math.min(start.x, x);
		let top = Math.min(start.y, y);
		let width = Math.abs(x - start.x);
		let height = Math.abs(y - start.y);
		if (mode === 'draw' && start.hit) {
			// Inside a table the pen draws a straight line along the drag's longer direction, across
			// the whole of the cell it starts in.
			const { box } = start.hit;
			const line = lineOfDrag(start, { x, y });
			if (line.direction === 'horizontal') {
				[left, width] = spanOf(line.from, line.to, box.left, box.right);
				[top, height] = [line.at, 0];
			} else {
				[top, height] = spanOf(line.from, line.to, box.top, box.bottom);
				[left, width] = [line.at, 0];
			}
		}
		Object.assign(preview.style, {
			left: `${left}px`,
			top: `${top}px`,
			width: `${width}px`,
			height: `${height}px`,
		});
		preview.hidden = mode === 'erase' || Math.max(width, height) < MIN_DRAG_PX;
	};

	const view = () => core.view;
	canvas.addEventListener(
		'pointerdown',
		(event) => {
			const editor = view();
			if (event.button !== 0 || !editor || !(event.target instanceof Node)) return;
			if (!canvas.contains(event.target) || preview.contains(event.target)) return;
			event.preventDefault();
			event.stopImmediatePropagation();
			const reason = freeformTableReason(core);
			say(reason);
			if (reason) return;
			start = { x: event.clientX, y: event.clientY, hit: hitCell(editor, event.target) };
			try {
				canvas.setPointerCapture(event.pointerId);
			} catch {
				// Synthetic pointers cannot be captured; the drag still ends on pointerup.
			}
		},
		{ capture: true, signal },
	);
	canvas.addEventListener('pointermove', (event) => showPreview(event.clientX, event.clientY), {
		signal,
	});
	canvas.addEventListener(
		'pointercancel',
		() => {
			start = undefined;
			preview.hidden = true;
		},
		{ signal },
	);
	canvas.addEventListener(
		'pointerup',
		(event) => {
			const from = start;
			start = undefined;
			preview.hidden = true;
			const editor = view();
			if (!from || !editor) return;
			event.preventDefault();
			event.stopImmediatePropagation();
			if (freeformTableReason(core)) return;
			const dx = event.clientX - from.x;
			const dy = event.clientY - from.y;
			const dragged = Math.max(Math.abs(dx), Math.abs(dy)) >= MIN_DRAG_PX;
			if (mode === 'erase') return erase(editor, from, event, dragged);
			if (!dragged) return;
			if (from.hit) return split(editor, from.hit, from, event);
			insertDrawn(editor, from, event);
		},
		{ capture: true, signal },
	);

	const split = (
		editor: EditorView,
		hit: CellHit,
		from: { x: number; y: number },
		end: PointerEvent,
	) => {
		const line = lineOfDrag(from, { x: end.clientX, y: end.clientY });
		const cells = drawnCells(editor, hit);
		const crossed = boxesCrossed(
			cells.map((cell) => cell.box),
			line,
		).flatMap((index) => cells[index]?.hit() ?? []);
		// A short line splits the cell it was started in; a longer one the cells it runs through.
		const first = crossed.find((cell) => cell.element === hit.element) ?? crossed[0] ?? hit;
		const { box } = first;
		const horizontal = line.direction === 'horizontal';
		const fraction = horizontal
			? (line.at - box.top) / (box.bottom - box.top || 1)
			: (line.at - box.left) / (box.right - box.left || 1);
		const drawn = drawLineInCell(
			editor,
			first,
			line.direction,
			!horizontal && first.rtl ? 1 - fraction : fraction,
			twipsFromPixels(core.contentWidth()),
			crossed,
		);
		say(drawn ? undefined : 'tableTab.drawLineRefused');
	};

	/** The cell sides along the Eraser's path, when it was dragged along a line of the table. */
	const erasedAlong = (
		editor: EditorView,
		hit: CellHit,
		from: { x: number; y: number },
		end: PointerEvent,
	): ErasedSide[] => {
		const cells = drawnCells(editor, hit);
		return sidesAlong(
			cells.map((cell) => cell.box),
			lineOfDrag(from, { x: end.clientX, y: end.clientY }),
			ERASE_REACH_PX,
		).flatMap(({ index, side }) => {
			const target = cells[index]?.hit();
			return target ? [{ target, side: logicalSide(target, side) }] : [];
		});
	};

	const erase = (
		editor: EditorView,
		from: { x: number; y: number; hit: CellHit | undefined },
		end: PointerEvent,
		dragged: boolean,
	) => {
		const root = canvas.getRootNode() as Document | ShadowRoot;
		const last = hitCell(editor, root.elementFromPoint?.(end.clientX, end.clientY) ?? null);
		const hit = from.hit ?? last;
		const along = dragged && hit ? erasedAlong(editor, hit, from, end) : [];
		if (along.length) return say(eraseCellSides(editor, along));
		// A click, or a drag along no line, erases the line nearest either end of it.
		const [choice] = [
			from.hit && touchedSide(from.hit, from.x, from.y),
			last && touchedSide(last, end.clientX, end.clientY),
		]
			.filter((entry) => entry !== undefined)
			.sort((a, b) => a.distance - b.distance);
		if (choice) say(eraseCellSides(editor, [choice]));
	};

	const insertDrawn = (editor: EditorView, from: { x: number; y: number }, end: PointerEvent) => {
		const place = placeForTable(
			editor,
			canvas,
			Math.min(from.x, end.clientX),
			Math.min(from.y, end.clientY),
		);
		// Undo the canvas zoom so the table has the size drawn at 100 percent.
		const width = twipsFromPixels(Math.abs(end.clientX - from.x) / place.scale);
		const height = twipsFromPixels(Math.abs(end.clientY - from.y) / place.scale);
		const maxWidth = twipsFromPixels(core.contentWidth());
		say(
			insertDrawnTable(
				editor,
				place.pos,
				Math.min(width, maxWidth || width),
				height,
				place.indentTwips,
			)
				? undefined
				: 'tableTab.drawTooSmall',
		);
	};
}
