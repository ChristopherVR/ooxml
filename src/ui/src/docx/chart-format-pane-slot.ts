// The chart Format pane's place beside the page. The pane and the chart engine it edits with load
// the first time it opens (a chart is selected by then), so a document without a chart never
// downloads them; until then an empty, hidden element holds its place.
import type { ChartFormatPaneHost, DocxChartFormatPane } from './chart-format-pane';

/** The docked chart Format pane, created on first open. */
export function chartFormatPaneSlot(host: ChartFormatPaneHost): DocxChartFormatPane {
	const slot = document.createElement('div');
	slot.className = 'dve-chart-format-pane';
	slot.hidden = true;
	let pane: DocxChartFormatPane | undefined;
	let loading: Promise<DocxChartFormatPane> | undefined;
	const load = () =>
		(loading ??= import('./chart-format-pane').then(({ createChartFormatPane }) => {
			pane = createChartFormatPane(host);
			slot.replaceWith(pane.element);
			return pane;
		}));
	return {
		get element() {
			return (pane?.element ?? slot) as DocxChartFormatPane['element'];
		},
		get isOpen() {
			return pane?.isOpen ?? false;
		},
		open(target) {
			void load().then((loaded) => loaded.open(target));
		},
		close() {
			pane?.close();
		},
		refresh() {
			pane?.refresh();
		},
	};
}
