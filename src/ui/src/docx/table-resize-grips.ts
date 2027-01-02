// The round grips a finger drags column and row borders by: a border itself is too thin to touch, and
// a drag inside the table scrolls or selects. They show beside the table that was tapped.
import type { EditorCore } from './editor-core';
import { borderOf, type TableBorder } from './table-resize-hit';
import { drawnCells, hitCell, type CellHit } from './table-freeform-hit';

interface GripActions {
	press(event: PointerEvent, border: TableBorder): boolean;
	fit(border: TableBorder): void;
}

/** Borders this close together (screen pixels) share a grip. */
const SAME_BORDER_PX = 4;

/** One border for each line across the table, and one for each row. */
function bordersOf(core: EditorCore, hit: CellHit): TableBorder[] {
	const found: TableBorder[] = [];
	const view = core.targetView()!;
	for (const cell of drawnCells(view, hit)) {
		const target = cell.hit();
		if (!target) continue;
		for (const side of ['left', 'right', 'bottom'] as const) {
			const border = borderOf(target, side);
			if (
				border &&
				!found.some(
					(other) => other.kind === border.kind && Math.abs(other.at - border.at) < SAME_BORDER_PX,
				)
			)
				found.push(border);
		}
	}
	return found;
}

export function attachResizeGrips(
	core: EditorCore,
	canvas: HTMLElement,
	actions: GripActions,
): void {
	const layer = document.createElement('div');
	layer.className = 'dve-table-resize-grips';
	layer.setAttribute('aria-hidden', 'true');
	const hide = () => layer.remove();
	const show = (target: Element) => {
		const view = core.targetView();
		const hit = view && hitCell(view, target);
		const table = hit?.element.closest('table, .dve-print-table')?.getBoundingClientRect();
		hide();
		if (!hit || !table) return;
		const borders = bordersOf(core, hit);
		layer.replaceChildren(
			...borders.map((border) => {
				const grip = document.createElement('div');
				grip.className = 'dve-table-resize-grip';
				grip.dataset.border = border.kind;
				Object.assign(
					grip.style,
					border.kind === 'column'
						? { left: `${border.at}px`, top: `${table.top}px` }
						: { left: `${table.left}px`, top: `${border.at}px` },
				);
				grip.addEventListener('pointerdown', (event) => {
					if (event.button !== 0) return;
					event.preventDefault();
					event.stopPropagation();
					actions.press(event, border);
				});
				grip.addEventListener('dblclick', (event) => {
					event.stopPropagation();
					if (border.kind === 'column') actions.fit(border);
				});
				return grip;
			}),
		);
		canvas.append(layer);
	};
	canvas.addEventListener('click', (event) => {
		const touch = (event as PointerEvent).pointerType === 'touch';
		const { target } = event;
		if (!(target instanceof Element) || layer.contains(target)) return;
		if (!touch || canvas.dataset.tableDraw) return hide();
		// After the tap has put the caret there, which can redraw the page.
		requestAnimationFrame(() => {
			const root = canvas.getRootNode() as Document | ShadowRoot;
			const under = root.elementFromPoint?.(event.clientX, event.clientY);
			if (under) show(under);
		});
	});
	canvas.addEventListener('pointerup', (event) => {
		// The borders are somewhere else after a drag.
		if (layer.contains(event.target as Node)) setTimeout(hide);
	});
	canvas.addEventListener('scroll', hide, { passive: true });
	canvas.addEventListener('keydown', hide);
}
