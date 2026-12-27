import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';

const clamp = (value: number, low: number, high: number) => Math.min(Math.max(value, low), high);

/** The element nearest to a point, and the point in it that is nearest. */
function nearestTo(elements: Iterable<Element>, x: number, y: number) {
	let found: { element: Element; left: number; top: number } | undefined;
	let nearest = Infinity;
	for (const element of elements) {
		const box = element.getBoundingClientRect();
		const left = clamp(x, box.left + 1, box.right - 1);
		// The last pixels of a line can already ask for the row below.
		const top = clamp(y, box.top + 3, box.bottom - 3);
		const distance = Math.hypot(x - left, y - top);
		if (distance >= nearest) continue;
		nearest = distance;
		found = { element, left, top };
	}
	return found;
}

/**
 * The text position nearest to a point in a cell. A point beside or below the text of the cell is
 * asked for in the text itself: the editor's own answer can be the text of the cell next to it.
 */
export function posInCell(view: EditorView, cell: Element, x: number, y: number) {
	const text = nearestTo(cell.querySelectorAll('p, h1, h2, h3, h4, h5, h6'), x, y);
	return view.posAtCoords({ left: text?.left ?? x, top: text?.top ?? y })?.pos;
}

/**
 * A press between the cells of a table with cell spacing lands on no text, and the browser puts
 * the caret before or after the table. Word puts it in the nearest cell; so does this.
 */
export function pressInTableGap(view: EditorView, event: MouseEvent): boolean {
	const target = event.target;
	if (!view.editable || event.button !== 0 || event.shiftKey || !(target instanceof HTMLElement))
		return false;
	const cell = cellByGap(target, event.clientX, event.clientY);
	const pos = cell && posInCell(view, cell, event.clientX, event.clientY);
	if (pos === undefined) return false;
	event.preventDefault();
	view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(pos))));
	view.focus();
	return true;
}

/** The cell nearest to a point between the cells of a table; undefined anywhere else. */
function cellByGap(target: Element, x: number, y: number): Element | undefined {
	if (!/^(?:table|tbody|tr)$/i.test(target.tagName)) return undefined;
	const table = target.closest('table');
	if (table?.style.borderCollapse !== 'separate') return undefined;
	return nearestTo(
		[...table.rows].flatMap((row) => [...row.cells]),
		x,
		y,
	)?.element;
}
