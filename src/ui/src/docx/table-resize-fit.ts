// AutoFit of one column (a double click on its border): the widest line its cells hold.
import { twipsFromPixels } from 'ooxml-core/units';
import type { EditorView } from 'prosemirror-view';
import type { TableAt } from './table-resize-edit';
import { slotsOf } from './table-restructure';

/**
 * What Word 16 leaves beside the longest line: 94 to 213 twips over 36 measured columns
 * (docx/__fixtures__/table-resize), depending on how its screen font rounds.
 */
const SLACK_TWIPS = 140;

/** The width of an element's content on lines that never wrap, in twips. */
function contentTwips(view: EditorView, cells: readonly HTMLElement[]): number[] {
	const paper = view.dom.parentElement?.cloneNode(false) as HTMLElement | null;
	const surface = view.dom.cloneNode(false) as HTMLElement;
	if (!paper || !view.dom.parentElement?.parentElement) return [];
	paper.replaceChildren(surface);
	paper.setAttribute('aria-hidden', 'true');
	paper.classList.add('dve-column-measure');
	surface.removeAttribute('contenteditable');
	const boxes = cells.map((cell) => {
		const box = document.createElement('div');
		for (const child of cell.childNodes) box.append(child.cloneNode(true));
		surface.append(box);
		return box;
	});
	view.dom.parentElement.parentElement.append(paper);
	// Offsets are free of the zoom.
	const widths = boxes.map((box) => (box.textContent ? twipsFromPixels(box.offsetWidth) : 0));
	paper.remove();
	return widths;
}

/** The width that shows column `column` (its own cells, not those that span it) without a break. */
export function fittedColumn(
	view: EditorView,
	{ table, tablePos }: TableAt,
	column: number,
): number | undefined {
	const cells: HTMLElement[] = [];
	const margins: number[] = [];
	const slots = slotsOf(table);
	table.forEach((row, rowOffset, rowIndex) =>
		row.forEach((cell, offset) => {
			const slot = slots[rowIndex]?.find((entry) => entry.cell === cell && !entry.offset);
			const dom = view.nodeDOM(tablePos + 2 + rowOffset + offset);
			if (slot?.col !== column || slot.span !== 1 || !(dom instanceof HTMLElement)) return;
			const style = getComputedStyle(dom);
			cells.push(dom);
			margins.push(
				twipsFromPixels(
					(Number.parseFloat(style.paddingLeft) || 0) +
						(Number.parseFloat(style.paddingRight) || 0),
				),
			);
		}),
	);
	const widths = contentTwips(view, cells);
	const widest = Math.max(
		0,
		...widths.map((width, index) => (width ? width + margins[index]! + SLACK_TWIPS : 0)),
	);
	// An empty column stays as it is, as in Word.
	return widest || undefined;
}
