// Dragging the borders of a table's columns and rows, as in Word: a column border takes the width
// from the column beside it, with Shift the table grows, with Ctrl the columns beyond it keep their
// proportions and with Ctrl+Shift they become equal; a row's lower border sets its minimum height;
// a double click fits a column to its text. Works on the editing surface and on the drawn pages.
// Loaded when a pointer first reaches a table.
import { loadWordTableTools, type ColumnDragMode, type WordTableTools } from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import { focusView } from './focus-view';
import { translate, type LocalizationKey } from './localization';
import { columnsNow, textRoomAt } from './table-columns-now';
import { posInCell } from './table-gap-click';
import {
	applyColumnMove,
	applyRowHeight,
	columnEdit,
	draggedRows,
	presentTable,
	rowsResizeReason,
	tableResizeReason,
	type ColumnDrag,
	type TableAt,
} from './table-resize-edit';
import { fittedColumn } from './table-resize-fit';
import { attachResizeGrips } from './table-resize-grips';
import { borderAt, type TableBorder } from './table-resize-hit';

/** A press that moves less than this (CSS pixels) is a click. */
const MIN_DRAG_PX = 2;
/** Another row's cell edge this near the pointer (CSS pixels) takes the border. */
const SNAP_PX = 3;
const NOTE_MS = 6000;
const MULTI_CLICK_MS = 500;

const tableOf = ({ hit }: TableBorder): TableAt => ({
	table: hit.table,
	tablePos: hit.tablePos,
	nested: hit.nested,
});

/** The rows whose cells are selected beside a column border, when it moves for them only. */
const rowsOf = (core: EditorCore, border: TableBorder) =>
	border.kind === 'column'
		? draggedRows(core, tableOf(border), border.index, border.hit.row)
		: undefined;

/** Why a border cannot be dragged now. */
const resizeReason = (core: EditorCore, border: TableBorder): LocalizationKey | undefined =>
	tableResizeReason(core, border.hit.table) ??
	(rowsOf(core, border) ? rowsResizeReason(core) : undefined);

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

/** Presses that the handles give back to the text, and so must not take again. */
const given = new WeakSet<Event>();

/**
 * Gives the text a press on a border that turned out to be a click: the caret goes where it would
 * have gone without the handles.
 */
function clickText(
	core: EditorCore,
	canvas: HTMLElement,
	press: PointerEvent,
	{ hit }: TableBorder,
): void {
	const { shiftKey } = press;
	// The browser places a click by whole pixels.
	const [clientX, clientY] = [Math.floor(press.clientX), Math.floor(press.clientY)];
	const root = canvas.getRootNode() as Document | ShadowRoot;
	const target = root.elementFromPoint(clientX, clientY);
	if (!target || !canvas.contains(target)) return;
	const send = (type: string, to: EventTarget) => {
		const event = new PointerEvent(type, press);
		given.add(event);
		return to.dispatchEvent(event);
	};
	// The drawn pages take it from here.
	const ours = send('pointerdown', target);
	send('pointerup', window);
	const view = core.targetView();
	if (!ours || !view || (view === core.view && core.pages.viewMode === 'print')) return;
	// Between the cells, and on the lines where they meet, the border's own cell is the nearest.
	const between = target.closest('table') && hit.element.isConnected ? hit.element : undefined;
	const cell = target.closest('td') ?? between;
	const pos = cell
		? posInCell(view, cell, clientX, clientY)
		: view.posAtCoords({ left: clientX, top: clientY })?.pos;
	if (pos === undefined) return;
	const { doc, selection, tr } = view.state;
	const { $head } = TextSelection.near(doc.resolve(pos));
	view.dispatch(
		tr.setSelection(TextSelection.between(shiftKey ? selection.$anchor : $head, $head)),
	);
	view.focus();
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
		const view = core.targetView();
		if (!view || canvas.dataset.tableDraw || canvas.classList.contains('dve-inking')) return;
		return borderAt(view, canvas, event.clientX, event.clientY);
	};
	const show = (border: TableBorder | undefined) => {
		if (border) canvas.dataset.tableResize = border.kind;
		else delete canvas.dataset.tableResize;
	};

	let abort: (() => void) | undefined;
	/** When a press was last given to the text. */
	let clicked = -Infinity;

	/** Follows one pointer from a press on `border` to its release. */
	const begin = (event: PointerEvent, border: TableBorder, grip: boolean) => {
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
				if (!moved) {
					if (grip) return;
					clicked = end.timeStamp;
					clickText(core, canvas, event, border);
					return;
				}
				const view = core.targetView();
				const at = view && presentTable(view.state.doc, tableOf(border));
				if (!at || !drag.apply(travel(end), dragMode(end), at))
					say('tableTab.resizeLocked', end.clientX, end.clientY);
				// The keyboard goes on in the document (undo); a touch would bring up its keyboard.
				else if (end.pointerType !== 'touch') focusView(view);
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
	const press = (event: PointerEvent, border: TableBorder, grip = false): boolean => {
		const reason = resizeReason(core, border);
		if (reason) {
			if (grip || reason !== 'tableTab.resizeLocked') say(reason, event.clientX, event.clientY);
			return false;
		}
		say(undefined);
		event.preventDefault();
		event.stopImmediatePropagation();
		begin(event, border, grip);
		return true;
	};

	const hover = (event: PointerEvent) => {
		if (abort || event.pointerType === 'touch') return;
		const border = event.buttons ? undefined : under(event);
		const reason = border && resizeReason(core, border);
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
			if (event.button !== 0 || event.pointerType === 'touch' || given.has(event)) return;
			const border = under(event);
			// A second and third press select the word and the paragraph beside a row's border.
			if (border?.kind === 'row' && event.timeStamp - clicked < MULTI_CLICK_MS)
				clicked = event.timeStamp;
			else if (border) press(event, border);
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
	const { hit, index } = border;
	const view = core.targetView();
	const columns = border.kind === 'column' && view && columnsNow(core, tools, view, border);
	const scale = columns ? columns.scale : border.scale;
	const twips = (px: number) => Math.round((px / scale) * 15);
	if (border.kind === 'row') {
		const height = rowHeight(border);
		return {
			guide: (px: number) => Math.max(px, (-height / 15) * scale),
			apply: (px: number, _mode: ColumnDragMode, now: TableAt) =>
				applyRowHeight(core, tools, now, index, height + twips(px)),
		};
	}
	// The columns of a right-to-left table grow to the left.
	const direction = hit.rtl ? -1 : 1;
	const edit = columnEdit(core, tools, tableOf(border));
	const widths = columns ? columns.widths : undefined;
	const rows = rowsOf(core, border);
	const drag = (px: number, mode: ColumnDragMode): ColumnDrag => ({
		edge: index,
		deltaTwips: twips(px) * direction,
		mode,
		widths,
		snapTwips: twips(SNAP_PX),
		rows,
	});
	return {
		guide: (px: number, mode: ColumnDragMode) =>
			(edit.travel(drag(px, mode)) / 15) * scale * direction,
		apply: (px: number, mode: ColumnDragMode, now: TableAt) =>
			applyColumnMove(core, tools, now, drag(px, mode)),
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
	const view = core.targetView();
	if (!view) return;
	const at = tableOf(border);
	const column = Math.max(0, border.index - 1);
	const fitted = fittedColumn(view, at, column);
	if (fitted === undefined) return;
	const widths = columnsNow(core, tools, view, border).widths ?? columnsOf(at);
	const current = widths[column];
	if (!current) return;
	// The table grows no wider than the text column for it.
	const others = widths.reduce((sum, width) => sum + width, 0) - current;
	const text = textRoomAt(core, view, at.tablePos);
	const inText = view === core.view;
	const room =
		at.nested || (inText && text === undefined)
			? current
			: (text ?? storyRoom(core, view)) - others;
	const width = Math.min(fitted, Math.max(current, room));
	applyColumnMove(core, tools, at, {
		edge: column + 1,
		deltaTwips: Math.round(width - current),
		mode: 'table',
		widths,
	});
}

/** The width of an open header, footer, note or text box, at most that of the text. */
function storyRoom(core: EditorCore, view: EditorView): number {
	const text = core.contentWidth();
	return twipsFromPixels(Math.min(view.dom.offsetWidth || text, text));
}

const columnsOf = ({ table }: TableAt): number[] => JSON.parse(String(table.attrs.grid ?? '[]'));
