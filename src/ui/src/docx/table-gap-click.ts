import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';

const clamp = (value: number, low: number, high: number) => Math.min(Math.max(value, low), high);

/**
 * A press between the cells of a table with cell spacing lands on no text, and the browser puts
 * the caret before or after the table. Word puts it in the nearest cell; so does this.
 */
export function pressInTableGap(view: EditorView, event: MouseEvent): boolean {
	const target = event.target;
	if (!view.editable || event.button !== 0 || event.shiftKey || !(target instanceof HTMLElement))
		return false;
	if (!/^(?:table|tbody|tr)$/i.test(target.tagName)) return false;
	const table = target.closest('table');
	if (table?.style.borderCollapse !== 'separate') return false;
	let nearest = Infinity;
	let left = 0;
	let top = 0;
	for (const row of table.rows)
		for (const cell of row.cells) {
			const box = cell.getBoundingClientRect();
			const x = clamp(event.clientX, box.left + 1, box.right - 1);
			const y = clamp(event.clientY, box.top + 1, box.bottom - 1);
			const distance = Math.hypot(event.clientX - x, event.clientY - y);
			if (distance >= nearest) continue;
			nearest = distance;
			left = x;
			top = y;
		}
	const found = nearest < Infinity && view.posAtCoords({ left, top });
	if (!found) return false;
	event.preventDefault();
	view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(found.pos))));
	view.focus();
	return true;
}
