// The chart Format pane's place beside the page. The pane and the chart engine it edits with load
// the first time it opens (a chart is selected by then), so a document without a chart never
// downloads them; until then an empty, hidden element holds its place.
import type { ChartFormatPaneHost, DocxChartFormatPane } from './chart-format-pane';
import { once } from './refresh-modules';

/**
 * The docked chart Format pane, created on first open. A pane that cannot load (offline) is
 * reported and tried again the next time it is opened.
 */
export function chartFormatPaneSlot(
	host: ChartFormatPaneHost,
	reportError: (cause: unknown) => void,
): DocxChartFormatPane {
	const slot = document.createElement('div');
	slot.className = 'dve-chart-format-pane';
	slot.hidden = true;
	let pane: DocxChartFormatPane | undefined;
	const load = once(() =>
		import('./chart-format-pane').then(({ createChartFormatPane }) => {
			pane = createChartFormatPane(host);
			slot.replaceWith(pane.element);
			return pane;
		}),
	);
	return {
		get element() {
			return (pane?.element ?? slot) as DocxChartFormatPane['element'];
		},
		get isOpen() {
			return pane?.isOpen ?? false;
		},
		open(target) {
			load()
				.then((loaded) => loaded.open(target))
				.catch(reportError);
		},
		close() {
			pane?.close();
		},
		refresh() {
			pane?.refresh();
		},
	};
}
