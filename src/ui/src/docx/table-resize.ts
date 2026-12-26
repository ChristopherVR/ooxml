// Dragging the borders of a table's columns and rows, as in Word: a column border takes the width
// from the column beside it, with Shift the table grows, with Ctrl the columns beyond it keep their
// proportions and with Ctrl+Shift they become equal; a row's lower border sets its minimum height;
// a double click fits a column to its text. Works on the editing surface and on the drawn pages.
// Loaded when a pointer first reaches a table.
import { loadWordTableTools, type ColumnDragMode, type WordTableTools } from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';
import type { EditorCore } from './editor-core';
import { focusView } from './focus-view';
import { translate, type LocalizationKey } from './localization';
import {
	applyColumnMove,
	applyRowHeight,
	columnEdit,
	tableResizeReason,
	type ColumnDrag,
	type TableAt,
} from './table-resize-edit';
import { fittedColumn } from './table-resize-fit';
import { attachResizeGrips } from './table-resize-grips';
import { borderAt, drawnColumns, type TableBorder } from './table-resize-hit';

/** A press that moves less than this (CSS pixels) is a click. */
const MIN_DRAG_PX = 2;
/** Another row's cell edge this near the pointer (CSS pixels) takes the border. */
const SNAP_PX = 3;
const NOTE_MS = 6000;

const tableOf = ({ hit }: TableBorder): TableAt => ({
	table: hit.table,
	tablePos: hit.tablePos,
	nested: hit.nested,
});

export const dragMode = (event: Pick<PointerEvent, 'shiftKey' | 'ctrlKey' | 'metaKey'>) => {
	const ctrl = event.ctrlKey || event.metaKey;
	const mode: ColumnDragMode = ctrl
		? event.shiftKey
			? 'even'
			: 'proportional'
		: event.shiftKey
			? 'table'
			: 'neighbour';
	return mode;
};

/** The height a row has now, in twips: its own when that is what is drawn. */
function rowHeight({ hit, index, at, scale }: TableBorder): number {
	const container = hit.element.closest('table, .dve-print-table');
	const drawn = [...(container?.querySelectorAll<HTMLElement>('tr, .dve-print-row') ?? [])]
		.filter((row) => row.closest('table, .dve-print-table') === container)
		.map((row) => row.getBoundingClientRect())
		.sort((a, b) => Math.abs(a.bottom - at) - Math.abs(b.bottom - at))[0];
	const style = getComputedStyle(hit.element);
	const px = (value: string) => Number.parseFloat(value) || 0;
	// The upper line and the upper and lower cell margins come on top of a row's own height.
	const around = twipsFromPixels(
		px(style.borderTopWidth) + px(style.paddingTop) + px(style.paddingBottom),
	);
	const height = twipsFromPixels((drawn?.height ?? 0) / scale);
	const own = Number(hit.table.maybeChild(index)?.attrs.properties?.heightTwips) || 0;
	return own && Math.abs(height - own) <= around + 30 ? own : Math.max(1, height - around);
}

/** Starts the handles on the canvas; `first` is the pointer that reached the table. */
export async function startTableResize(
	core: EditorCore,
	canvas: HTMLElement,
	first: PointerEvent,
): Promise<void> {
	const tools = await loadWordTableTools();
	const guide = document.createElement('div');
	guide.className = 'dve-table-resize-guide';
	guide.hidden = true;
	const note = document.createElement('div');
	note.className = 'dve-table-resize-note';
	note.setAttribute('role', 'status');
	note.hidden = true;
	canvas.append(guide, note);
	let noteTimer: ReturnType<typeof setTimeout> | undefined;
	const say = (key: LocalizationKey | undefined, x = 0, y = 0) => {
		clearTimeout(noteTimer);
		note.hidden = !key;
		note.textContent = key ? translate(core.locale, key) : '';
		if (!key) return;
		Object.assign(note.style, { left: `${x + 12}px`, top: `${y + 12}px` });
		noteTimer = setTimeout(() => (note.hidden = true), NOTE_MS);
	};

	/** The border under the pointer, unless another tool has the canvas. */
	const under = (event: MouseEvent): TableBorder | undefined => {
		const { view } = core;
		if (!view || canvas.dataset.tableDraw || canvas.classList.contains('dve-inking')) return;
		return borderAt(view, canvas, event.clientX, event.clientY);
	};
	const show = (border: TableBorder | undefined) => {
		if (border) canvas.dataset.tableResize = border.kind;
		else delete canvas.dataset.tableResize;
	};

	let abort: (() => void) | undefined;

	/** Follows one pointer from a press on `border` to its release. */
	const begin = (event: PointerEvent, border: TableBorder) => {
		abort?.();
		const start = { x: event.clientX, y: event.clientY };
		const session = new AbortController();
		const { signal } = session;
		const drag = dragOf(core, tools, border);
		let moved = false;
		const finish = () => {
			session.abort();
			abort = undefined;
			guide.hidden = true;
			show(undefined);
		};
		abort = finish;
		const travel = (end: PointerEvent) => {
			const [dx, dy] = [end.clientX - start.x, end.clientY - start.y];
			return border.kind === 'column' ? dx : dy;
		};
		const root = canvas.getRootNode();
		window.addEventListener(
			'pointermove',
			(next) => {
				if (next.pointerId !== event.pointerId) return;
				moved ||= Math.abs(travel(next)) >= MIN_DRAG_PX;
				if (!moved) return;
				next.preventDefault();
				placeGuide(guide, canvas, border, drag.guide(travel(next), dragMode(next)));
			},
			{ signal },
		);
		window.addEventListener(
			'pointerup',
			(end) => {
				if (end.pointerId !== event.pointerId) return;
				finish();
				// Someone else's change can have moved the table: what was measured is gone then.
				const same = core.view?.state.doc.nodeAt(border.hit.tablePos) === border.hit.table;
				if (!moved || !same) return;
				if (!drag.apply(travel(end), dragMode(end)))
					say('tableTab.resizeLocked', end.clientX, end.clientY);
				// The keyboard goes on in the document (undo); a touch would bring up its keyboard.
				else if (end.pointerType !== 'touch') focusView(core.view);
			},
			{ signal, capture: true },
		);
		window.addEventListener('pointercancel', finish, { signal });
		window.addEventListener('blur', finish, { signal });
		root.addEventListener(
			'keydown',
			(key) => {
				if (!(key instanceof KeyboardEvent) || key.key !== 'Escape') return;
				key.preventDefault();
				key.stopImmediatePropagation();
				finish();
			},
			{ signal, capture: true },
		);
	};

	/** A press on `border`: false when its table cannot be resized, and the press is the text's. */
	const press = (event: PointerEvent, border: TableBorder, always = false): boolean => {
		const reason = tableResizeReason(core, border.hit.table);
		if (reason) {
			if (always || reason !== 'tableTab.resizeLocked') say(reason, event.clientX, event.clientY);
			return false;
		}
		say(undefined);
		event.preventDefault();
		event.stopImmediatePropagation();
		begin(event, border);
		return true;
	};

	const hover = (event: PointerEvent) => {
		if (abort || event.pointerType === 'touch') return;
		const border = event.buttons ? undefined : under(event);
		const reason = border && tableResizeReason(core, border.hit.table);
		show(reason ? undefined : border);
		// A locked table says why its borders stay where they are, and its text can still be selected.
		if (reason) canvas.title = translate(core.locale, reason);
		else if (canvas.title) canvas.removeAttribute('title');
	};
	canvas.addEventListener('pointermove', hover);
	canvas.addEventListener('pointerleave', () => show(undefined));
	canvas.addEventListener(
		'pointerdown',
		(event) => {
			// A finger scrolls and selects: it has its own grips.
			if (event.button !== 0 || event.pointerType === 'touch') return;
			const border = under(event);
			if (border) press(event, border);
		},
		{ capture: true },
	);
	canvas.addEventListener(
		'dblclick',
		(event) => {
			const border = under(event);
			if (border?.kind !== 'column' || tableResizeReason(core, border.hit.table)) return;
			event.preventDefault();
			event.stopImmediatePropagation();
			fitColumn(core, tools, border);
		},
		{ capture: true },
	);
	attachResizeGrips(core, canvas, {
		press: (event, border) => press(event, border, true),
		fit: (border) => fitColumn(core, tools, border),
	});
	hover(first);
}

/** The edit one drag makes, by how far the pointer is from where it started. */
function dragOf(core: EditorCore, tools: WordTableTools, border: TableBorder) {
	const { scale, hit, index } = border;
	const twips = (px: number) => Math.round((px / scale) * 15);
	const at = tableOf(border);
	if (border.kind === 'row') {
		const height = rowHeight(border);
		return {
			guide: (px: number) => Math.max(px, (-height / 15) * scale),
			apply: (px: number) => applyRowHeight(core, tools, at, index, height + twips(px)),
		};
	}
	// The columns of a right-to-left table grow to the left.
	const direction = hit.rtl ? -1 : 1;
	const edit = columnEdit(core, tools, at);
	const widths = core.view && drawnColumns(core.view, border);
	const drag = (px: number, mode: ColumnDragMode): ColumnDrag => ({
		edge: index,
		deltaTwips: twips(px) * direction,
		mode,
		widths,
		snapTwips: twips(SNAP_PX),
	});
	return {
		guide: (px: number, mode: ColumnDragMode) =>
			(edit.travel(drag(px, mode)) / 15) * scale * direction,
		apply: (px: number, mode: ColumnDragMode) => applyColumnMove(core, tools, at, drag(px, mode)),
	};
}

function placeGuide(
	guide: HTMLElement,
	canvas: HTMLElement,
	border: TableBorder,
	offset: number,
): void {
	const frame = canvas.getBoundingClientRect();
	const at = `${border.at + offset}px`;
	Object.assign(
		guide.style,
		border.kind === 'column'
			? { left: at, top: `${frame.top}px`, width: '0', height: `${canvas.clientHeight}px` }
			: { left: `${frame.left}px`, top: at, width: `${canvas.clientWidth}px`, height: '0' },
	);
	guide.hidden = false;
}

/** Fits the column that ends at `border` (the first one, at the table's start) to its text. */
function fitColumn(core: EditorCore, tools: WordTableTools, border: TableBorder): void {
	const { view } = core;
	if (!view) return;
	const at = tableOf(border);
	const column = Math.max(0, border.index - 1);
	const fitted = fittedColumn(view, at, column);
	if (fitted === undefined) return;
	const widths = drawnColumns(view, border) ?? columnsOf(at);
	const current = widths[column];
	if (!current) return;
	// The table grows no wider than the text column for it.
	const others = widths.reduce((sum, width) => sum + width, 0) - current;
	const room = at.nested ? current : twipsFromPixels(core.contentWidth()) - others;
	const width = Math.min(fitted, Math.max(current, room));
	applyColumnMove(core, tools, at, {
		edge: column + 1,
		deltaTwips: Math.round(width - current),
		mode: 'table',
		widths,
	});
}

const columnsOf = ({ table }: TableAt): number[] => JSON.parse(String(table.attrs.grid ?? '[]'));
