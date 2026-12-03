// Per-view zoom of a sheet view. Excel keeps one zoom for each of Normal, Page Layout and Page
// Break Preview (`zoomScaleNormal`, `zoomScalePageLayoutView`, `zoomScaleSheetLayoutView`) and
// `zoomScale` repeats the one of the view shown. Measured with Excel COM: a view never zoomed
// opens at 100% (Normal, Page Layout) or 60% (Page Break Preview).
import type { SheetView, SheetViewKey, SheetViewMode } from './model';

export const VIEW_ZOOM_DEFAULT: Readonly<Record<SheetViewKey, number>> = {
	normal: 100,
	pageLayout: 100,
	pageBreakPreview: 60,
};

/** The `sheetView` attribute that holds each view's zoom. */
export const VIEW_ZOOM_ATTRIBUTE: Readonly<Record<SheetViewKey, string>> = {
	normal: 'zoomScaleNormal',
	pageLayout: 'zoomScalePageLayoutView',
	pageBreakPreview: 'zoomScaleSheetLayoutView',
};

export const VIEW_KEYS: readonly SheetViewKey[] = ['normal', 'pageLayout', 'pageBreakPreview'];

export const viewKeyOf = (mode: SheetViewMode | undefined): SheetViewKey => mode ?? 'normal';

/** The zoom of any view of `view`: the shown one is `zoom`, the others come from `otherZooms`. */
export function zoomOfView(view: SheetView, key: SheetViewKey): number {
	if (key === viewKeyOf(view.mode)) return view.zoom;
	return view.otherZooms?.[key] ?? VIEW_ZOOM_DEFAULT[key];
}

/**
 * Switches `view` to `mode` in place: the zoom of the view being left is kept in `otherZooms` and
 * the new view's own zoom (or its default) becomes `zoom`.
 */
export function switchViewMode(view: SheetView, mode: SheetViewMode | undefined): void {
	const from = viewKeyOf(view.mode);
	const to = viewKeyOf(mode);
	if (from === to) return;
	const others = { ...view.otherZooms };
	others[from] = view.zoom;
	view.zoom = others[to] ?? VIEW_ZOOM_DEFAULT[to];
	delete others[to];
	if (Object.keys(others).length) view.otherZooms = others;
}
