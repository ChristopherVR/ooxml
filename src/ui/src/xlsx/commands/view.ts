// View tab: Normal view, Show (formula bar, gridlines, headings), Zoom, Split and Freeze Panes. Also the
// Help tab commands (keyboard shortcuts, feature status).
import { createGridMetrics, type CellAddress, type SheetViewMode } from 'ooxml-core/xlsx';
import type { Command } from 'ooxml-core/xlsx/ui';
import { activeView, viewEditsOf, type EditorContext } from 'ooxml-core/xlsx/ui';
import { icon } from 'ooxml-core/xlsx/ui';
import { target, viewing } from 'ooxml-core/xlsx/ui';
import { customizationOf } from '../customization';
import { followHelpLink } from '../help-links';

export const currentZoom = (ctx: EditorContext): number =>
	ctx.grid()?.zoom() ?? activeView(ctx)?.zoom ?? 100;

export function setZoom(ctx: EditorContext, percent: number): void {
	const value = Math.max(10, Math.min(400, Math.round(percent)));
	const grid = ctx.grid();
	if (grid) grid.setZoom(value);
	else {
		const t = target(ctx);
		if (t) viewEditsOf(ctx)?.setViewState(t.sheet, { zoom: value });
	}
	ctx.requestRender();
}

/** The zoom at which the selection fills the visible grid (10 to 400 percent). */
export function zoomToFit(ctx: EditorContext): number | undefined {
	const t = target(ctx);
	if (!t) return undefined;
	const pane = ctx.root.querySelector?.<HTMLElement>('[part="grid"]');
	const width = pane?.clientWidth || 800;
	const height = pane?.clientHeight || 500;
	const metrics = createGridMetrics(t.ws, { zoom: 100 });
	const r = t.range;
	const w = metrics.colLeft(r.end.col) + metrics.colWidth(r.end.col) - metrics.colLeft(r.start.col);
	const h = metrics.rowTop(r.end.row) + metrics.rowHeight(r.end.row) - metrics.rowTop(r.start.row);
	// Leave room for the row and column headers.
	const fit = Math.min((width - 40) / Math.max(1, w), (height - 24) / Math.max(1, h));
	return Math.max(10, Math.min(400, Math.floor(fit * 100)));
}

const frozen = (ctx: EditorContext): boolean => !!activeView(ctx)?.freeze;

function freeze(ctx: EditorContext, rows: number, cols: number, start?: CellAddress): void {
	const t = target(ctx);
	if (!t) return;
	viewEditsOf(ctx)?.setFreeze(
		t.sheet,
		rows || cols ? { rows, cols, ...(start ? { start } : {}) } : undefined,
	);
}

/** The first cell in the window: what Freeze Top Row and Freeze First Column keep in view. */
const firstVisible = (ctx: EditorContext): CellAddress =>
	ctx.grid()?.firstVisible?.() ?? { row: 0, col: 0 };

/**
 * Freezes the first row or column of the window. Hidden ones before the first that shows are frozen
 * with it, or the pane would have no size.
 */
function freezeFirst(ctx: EditorContext, axis: 'row' | 'col'): void {
	const t = target(ctx);
	if (!t) return;
	const first = firstVisible(ctx);
	const metrics = createGridMetrics(t.ws, { zoom: 100 });
	const shown =
		axis === 'row'
			? metrics.rowAt(metrics.rowTop(first.row))
			: metrics.colAt(metrics.colLeft(first.col));
	const size = axis === 'row' ? metrics.rowHeight(shown) : metrics.colWidth(shown);
	const count = size > 0 ? Math.max(1, shown - first[axis] + 1) : 1;
	freeze(ctx, axis === 'row' ? count : 0, axis === 'col' ? count : 0, first);
}

/**
 * Freezes the visible rows above and columns left of `active`. The first cell of the window, and one
 * scrolled out of it, freeze half of the rows and columns the window shows, as in Excel 16.
 */
function freezeAt(ctx: EditorContext, active: CellAddress): void {
	const first = firstVisible(ctx);
	const last = ctx.grid()?.lastVisible?.();
	const outside =
		active.row < first.row ||
		active.col < first.col ||
		(last && (active.row > last.row || active.col > last.col));
	let rows = active.row - first.row;
	let cols = active.col - first.col;
	if (outside || (!rows && !cols)) {
		rows = Math.max(1, Math.floor(((last?.row ?? first.row) - first.row + 1) / 2));
		cols = Math.max(1, Math.floor(((last?.col ?? first.col) - first.col + 1) / 2));
	}
	freeze(ctx, rows, cols, first);
}

const split = (ctx: EditorContext): boolean => !!activeView(ctx)?.split;

/** View > Split: splits the window above and left of the active cell, or removes the split. */
function toggleSplit(ctx: EditorContext): void {
	const t = target(ctx);
	if (!t) return;
	if (split(ctx)) return viewEditsOf(ctx)?.setSplit(t.sheet, undefined);
	const next = ctx.grid()?.splitAt?.(t.active);
	if (next) viewEditsOf(ctx)?.setSplit(t.sheet, next.split, next.topLeft);
}

interface FormulaBarHost {
	showFormulaBar: boolean;
}
const formulaBarHost = (ctx: EditorContext): FormulaBarHost | undefined =>
	'showFormulaBar' in ctx.host ? (ctx.host as unknown as FormulaBarHost) : undefined;

const viewMode = (ctx: EditorContext) => activeView(ctx)?.mode;

/** Switches the active sheet's view (`sheetView/@view`); Normal is no mode. */
export function setViewMode(ctx: EditorContext, mode: SheetViewMode | undefined): void {
	const t = target(ctx);
	if (!t || viewMode(ctx) === mode) return;
	viewEditsOf(ctx)?.setViewState(t.sheet, { mode });
	ctx.requestRender();
}

function workbookViewCommands(): Command[] {
	const entry = (
		id: string,
		label: string,
		glyph: 'normalView' | 'pageLayoutView' | 'pageBreakView',
		mode: SheetViewMode | undefined,
	) =>
		viewing({
			id,
			label,
			icon: icon(glyph),
			checked: (ctx) => viewMode(ctx) === mode,
			run: (ctx) => setViewMode(ctx, mode),
		});
	return [
		entry('view.normal', 'Normal', 'normalView', undefined),
		entry('view.page-break-preview', 'Page Break Preview', 'pageBreakView', 'pageBreakPreview'),
		entry('view.page-layout', 'Page Layout', 'pageLayoutView', 'pageLayout'),
		{
			id: 'view.sheet-view',
			label: 'Sheet View',
			icon: icon('customViews'),
			enabled: (ctx) => !!ctx.session() && !ctx.readOnly() && !target(ctx)?.ws.protection,
			run: (ctx) => void ctx.dialogs.open('sheet-view'),
		},
		{
			id: 'view.custom-views',
			label: 'Custom Views',
			icon: icon('customViews'),
			enabled: (ctx) => !!ctx.session() && !ctx.readOnly(),
			run: (ctx) => void ctx.dialogs.open('custom-views'),
		},
	];
}

export function viewCommands(): Command[] {
	return [
		...workbookViewCommands(),
		{
			id: 'view.formula-bar',
			label: 'Formula Bar',
			icon: icon('formulaBar'),
			enabled: (ctx) => !!formulaBarHost(ctx),
			checked: (ctx) => formulaBarHost(ctx)?.showFormulaBar !== false,
			run: (ctx) => {
				const host = formulaBarHost(ctx);
				if (host) host.showFormulaBar = !host.showFormulaBar;
			},
		},
		viewing({
			id: 'view.zoom',
			label: 'Zoom',
			icon: icon('zoom'),
			run: (ctx) => void ctx.dialogs.open('zoom'),
		}),
		viewing({
			id: 'view.zoom-100',
			label: '100%',
			icon: icon('zoom100'),
			checked: (ctx) => currentZoom(ctx) === 100,
			run: (ctx) => setZoom(ctx, 100),
		}),
		viewing({
			id: 'view.zoom-selection',
			label: 'Zoom to Selection',
			icon: icon('zoomSelection'),
			run: (ctx) => {
				const zoom = zoomToFit(ctx);
				const t = target(ctx);
				if (zoom === undefined || !t) return;
				setZoom(ctx, zoom);
				ctx.grid()?.scrollTo(t.range.start);
			},
		}),
		viewing({
			id: 'view.split',
			label: 'Split',
			icon: icon('split'),
			checked: split,
			run: toggleSplit,
		}),
		viewing({
			id: 'view.freeze-panes',
			label: 'Freeze Panes',
			icon: icon('freeze'),
			checked: frozen,
			run: (ctx) => {
				const t = target(ctx);
				if (!t) return;
				if (frozen(ctx)) return freeze(ctx, 0, 0);
				freezeAt(ctx, t.active);
			},
		}),
		viewing({
			id: 'view.freeze-top-row',
			label: 'Freeze Top Row',
			icon: icon('freeze'),
			run: (ctx) => freezeFirst(ctx, 'row'),
		}),
		viewing({
			id: 'view.freeze-first-column',
			label: 'Freeze First Column',
			icon: icon('freeze'),
			run: (ctx) => freezeFirst(ctx, 'col'),
		}),
		viewing({
			id: 'view.unfreeze',
			label: 'Unfreeze Panes',
			icon: icon('freeze'),
			enabled: frozen,
			run: (ctx) => freeze(ctx, 0, 0),
		}),
		{
			id: 'help.shortcuts',
			label: 'Keyboard Shortcuts',
			icon: icon('keyboard'),
			shortcut: 'Ctrl+/',
			run: async (ctx) => {
				// The shell owns the shortcut help panel; use its command when it registered one.
				for (const id of [
					'shell.shortcut-help',
					'keyboard.shortcut-help',
					'help.keyboard-shortcuts',
				])
					if (ctx.commands.get(id)) return void (await ctx.commands.run(id));
				void ctx.dialogs.open('shortcut-help');
			},
		},
		...(['help', 'training', 'feedback'] as const).map((key): Command => ({
			id: `help.${key}`,
			label: key === 'help' ? 'Help' : key === 'training' ? 'Training' : 'Feedback',
			icon: icon(key === 'help' ? 'helpCircle' : key),
			run: (ctx) => followHelpLink(ctx.host.ownerDocument, customizationOf(ctx).help[key]),
		})),
		{
			id: 'help.feature-status',
			label: 'About and Feature Status',
			icon: icon('info'),
			run: (ctx) => void ctx.dialogs.open('feature-status'),
		},
	];
}
