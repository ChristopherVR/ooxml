// Opens the cell / row header / column header context menus from right click, Shift+F10 or the
// ContextMenu key, with the state the item builders need.
import { MAX_COL, MAX_ROW, type CellRange } from 'ooxml-core/xlsx';
import { colsRange, rowsRange, type MenuEntry } from 'ooxml-core/xlsx/ui';
import { openContextMenu } from '../context-menu/index';
import { menuEntries } from '../context-menu/host-api';
import type { GridView } from './grid-view';
import { samePlace } from './grid-pointer';
import { hostMenu } from '../customization';

export type MenuKind = 'cell' | 'row' | 'col';

function rangeKind(r: CellRange): MenuKind {
	const allCols = r.start.col === 0 && r.end.col === MAX_COL;
	const allRows = r.start.row === 0 && r.end.row === MAX_ROW;
	if (allCols === allRows) return 'cell';
	return allCols ? 'row' : 'col';
}

/** Which menu the current selection calls for (whole rows / columns get the header menus). */
export function menuKindFor(view: GridView): MenuKind {
	const ranges = view.ctx.selection.get().ranges;
	const kind = ranges[0] && rangeKind(ranges[0]);
	return kind && ranges.every((r) => rangeKind(r) === kind) ? kind : 'cell';
}

/** Insert and Delete use the first range. A selected column must never supply a row count. */
function selectHeader(view: GridView, kind: 'row' | 'col', at: number): void {
	const { ranges } = view.ctx.selection.get();
	const groups = ranges.filter((r) => rangeKind(r) === kind);
	const hit = groups.find((r) => at >= r.start[kind] && at <= r.end[kind]);
	if (hit && hit === ranges[0] && groups.length === ranges.length) return;
	const range = hit ?? (kind === 'row' ? rowsRange(at, at) : colsRange(at, at));
	view.ctx.selection.set({
		sheet: view.sheetIndex(),
		active: range.start,
		anchor: range.start,
		ranges: hit ? [hit, ...groups.filter((r) => r !== hit)] : [range],
	});
}

function hiddenInSelection(view: GridView, axis: 'row' | 'col'): boolean {
	const ranges = view.ctx.selection.get().ranges;
	const m = view.metrics;
	for (const r of ranges) {
		const from = axis === 'row' ? r.start.row : r.start.col;
		const to = Math.min(axis === 'row' ? r.end.row : r.end.col, from + 2000);
		for (let i = from; i <= to; i++)
			if (axis === 'row' ? m.isRowHidden(i) : m.isColHidden(i)) return true;
	}
	return false;
}

export function openGridMenu(
	view: GridView,
	kind: MenuKind,
	x: number,
	y: number,
	refocus: () => void,
): void {
	const ctx = view.ctx;
	const menu = kind === 'col' ? 'column' : kind;
	// The grid measures hidden rows and columns (including filtered ones) itself.
	const build = (): MenuEntry[] =>
		menuEntries(ctx, {
			kind: menu,
			sheet: view.sheetIndex(),
			...(kind === 'cell' ? {} : { hiddenInSelection: hiddenInSelection(view, kind) }),
		});
	openContextMenu(ctx, build(), x, y, {
		restoreFocus: refocus,
		offer: { input: { kind: menu, sheet: view.sheetIndex() }, build },
		...hostMenu(ctx, menu, view.sheetIndex()),
	});
}

/** Opens the menu for the active cell's position (keyboard). */
export function openMenuAtActive(view: GridView, refocus: () => void): void {
	const box = view.geometry.rangeBox(view.activeRange());
	const rect = view.view.getBoundingClientRect();
	openGridMenu(
		view,
		menuKindFor(view),
		rect.left + box.x + box.w / 2,
		rect.top + box.y + box.h,
		refocus,
	);
}

export function wireMenus(view: GridView, refocus: () => void): () => void {
	const onMenu = (event: MouseEvent) => {
		const target = event.target as Element;
		if (target.closest('.xg-editor-host.xg-editing, .xg-popup')) return;
		event.preventDefault();
		const hit = view.hitClient(event.clientX, event.clientY);
		const kind: MenuKind =
			hit.area === 'row-header' ? 'row' : hit.area === 'col-header' ? 'col' : 'cell';
		if (kind !== 'cell') selectHeader(view, kind, hit[kind]);
		const open = () => openGridMenu(view, kind, event.clientX, event.clientY, refocus);
		// A click that a script made up never runs a macro, and the keyboard's menu key (which the
		// browser reports as this event with no button) is no click.
		const asked =
			event.isTrusted && event.button >= 0 && !target.closest('.xg-obj')
				? view.ctx.askMacros?.('BeforeRightClick', view.ctx.selection.get().ranges)
				: undefined;
		if (!asked) return open();
		const still = samePlace(view);
		void asked.then((proceed) => {
			if (proceed && still()) open();
		});
	};
	view.view.addEventListener('contextmenu', onMenu);
	return () => view.view.removeEventListener('contextmenu', onMenu);
}
