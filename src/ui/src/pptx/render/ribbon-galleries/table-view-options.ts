/**
 * Table view preferences: what the editing canvas shows of a table without changing the deck.
 * View Gridlines (Table Layout > Table) is the first. A viewer keeps one store for its life, passes
 * it to the galleries as `RibbonGalleryContext.tableView` and mirrors it onto its root with
 * {@link bindTableViewOptions}; a shared stylesheet draws the lines from that attribute, in the
 * editing canvas only (never in an export, a print or the slide show).
 *
 * @module render/ribbon-galleries/table-view-options
 */

/** Root attribute the editor stylesheet reads: `on` while View Gridlines is switched on. */
export const TABLE_GRIDLINES_ATTRIBUTE = 'data-pptx-table-gridlines';

/** A viewer's table view preferences: read, replace and watch them. */
export interface TableViewOptionsStore {
	gridlines(): boolean;
	setGridlines(on: boolean): void;
	subscribe(listener: () => void): () => void;
}

/** A viewer's table view preferences, starting with the gridlines hidden. */
export function createTableViewOptions(initialGridlines = false): TableViewOptionsStore {
	let gridlines = initialGridlines;
	const listeners = new Set<() => void>();
	return {
		gridlines: () => gridlines,
		setGridlines(on) {
			if (on === gridlines) {
				return;
			}
			gridlines = on;
			for (const listener of [...listeners]) listener();
		},
		subscribe(listener) {
			listeners.add(listener);
			return () => {
				listeners.delete(listener);
			};
		},
	};
}

/**
 * Mirror the store onto `root` (the viewer's editor root) and keep it there; returns the unbind.
 * Nothing is written to the deck: the attribute lives on the host element only.
 */
export function bindTableViewOptions(store: TableViewOptionsStore, root: Element): () => void {
	const sync = (): void => {
		if (store.gridlines()) {
			root.setAttribute(TABLE_GRIDLINES_ATTRIBUTE, 'on');
		} else {
			root.removeAttribute(TABLE_GRIDLINES_ATTRIBUTE);
		}
	};
	sync();
	const off = store.subscribe(sync);
	return () => {
		off();
		root.removeAttribute(TABLE_GRIDLINES_ATTRIBUTE);
	};
}
