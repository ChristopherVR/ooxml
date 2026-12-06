// The Chart Design tab: Word's contextual tab for a selected chart. It appears while a chart is
// selected and offers the edits the shared chart core supports here: the legend, Edit Data and
// Change Chart Type, and Format Selection, which opens the shared chart Format pane docked beside
// the page (`chart-format-pane.ts`). Quick Layout, Change Colors and Chart Styles are the shared
// Chart Design galleries (`chart-design-galleries.ts`, loaded with the first chart selection).
import type { EditorState } from 'prosemirror-state';
import type { DocumentModel } from 'ooxml-core/docx';
import { selectedChart } from 'ooxml-core/docx/ui';
import { defineGallery, type OfficeGalleryPickEvent } from '../ribbon/gallery';
import type { ChartDesignGalleryKind } from './chart-design-galleries';
import { emit } from './events';
import { group, menuSelect, tool } from './ribbon-parts';
import { isTabHidden, panelOf, selectTab, setTabHidden } from './ribbon-tab-api';

const LEGEND: Array<[string, string]> = [
	['none', 'None'],
	['r', 'Right'],
	['t', 'Top'],
	['l', 'Left'],
	['b', 'Bottom'],
];

const ELEMENTS: Array<[string, string]> = [
	['title', 'Chart Title'],
	['legend', 'Legend'],
	['dataLabels', 'Data Labels'],
];

/** An empty gallery of the tab; `chart-design-galleries.ts` fills it, a pick is a ribbon action. */
export function chartDesignGallery(kind: ChartDesignGalleryKind): HTMLElement {
	defineGallery();
	const gallery = document.createElement('office-ui-gallery');
	gallery.dataset.chartGallery = kind;
	gallery.addEventListener('office-gallery-pick', (event) => {
		const { itemId } = (event as OfficeGalleryPickEvent).detail;
		emit(gallery, 'ribbon-action', { type: 'chart', key: 'design', gallery: kind, item: itemId });
	});
	return gallery;
}

type Galleries = typeof import('./chart-design-galleries');
let galleries: Galleries | undefined;
let loadingGalleries: Promise<Galleries> | undefined;

export function buildChartDesignPanel(panel: HTMLElement): void {
	panel.append(
		group(
			'Chart Layouts',
			menuSelect(
				'Add Chart Element',
				'chartType',
				ELEMENTS,
				(value) => ({ type: 'chart', key: 'addElement', value }),
				{ momentary: true },
			),
			chartDesignGallery('layouts'),
			menuSelect('Legend', 'legend', LEGEND, (value) => ({ type: 'chart', key: 'legend', value }), {
				momentary: true,
			}),
		),
		group('Chart Styles', chartDesignGallery('colors'), chartDesignGallery('styles')),
		group(
			'Data',
			tool(
				'Switch Row/Column',
				'chartType',
				{ type: 'chart', key: 'switchRowColumn' },
				{ large: true, caption: 'Switch Row/Column' },
			),
			tool(
				'Select Data',
				'editData',
				{ type: 'formatDialog', kind: 'chartData' },
				{ large: true, caption: 'Select Data' },
			),
			tool(
				'Edit Data',
				'editData',
				{ type: 'formatDialog', kind: 'chartData' },
				{ large: true, caption: 'Edit Data' },
			),
		),
		group(
			'Type',
			tool(
				'Change Chart Type',
				'chartType',
				{ type: 'formatDialog', kind: 'changeChartType' },
				{ large: true, caption: 'Change Chart Type' },
			),
		),
		group(
			'Current Selection',
			tool(
				'Format Selection',
				'formatSelection',
				{ type: 'chart', key: 'format' },
				{ large: true, caption: 'Format Selection' },
			),
		),
	);
}

/** Shows the tab while a chart is selected (switching to it on entry) and fills its controls. */
export function syncChartDesign(
	toolbar: HTMLElement,
	state: EditorState,
	editable: boolean,
	theme?: DocumentModel['theme'],
): void {
	const panel = panelOf(toolbar, 'chart-design');
	if (!panel) return;
	const chart = selectedChart(state);
	const entering = isTabHidden(panel) && !!chart;
	setTabHidden(toolbar, 'chart-design', 'contextual', !chart);
	if (entering) selectTab(toolbar, 'chart-design');
	const active = Boolean(chart?.editable && editable);
	for (const control of panel.querySelectorAll<HTMLButtonElement | HTMLSelectElement>(
		'button, select',
	))
		// A gallery sets its own buttons from its state.
		if (!control.closest('office-ui-gallery')) control.disabled = !active;
	if (galleries) galleries.syncChartDesignGalleries(panel, chart?.chart, active, theme);
	else if (chart)
		void (loadingGalleries ??= import('./chart-design-galleries')).then((loaded) => {
			galleries = loaded;
			const current = selectedChart(state);
			loaded.syncChartDesignGalleries(panel, current?.chart, active, theme);
		});
	if (!chart) return;

	const legend = panel.querySelector<HTMLSelectElement>(
		'[data-localearialabel="Legend"], [aria-label="Legend"]',
	);
	if (legend)
		legend.value =
			chart.chart.chartSpace?.legend?.position ??
			chart.chart.chartExSpace?.legend?.position ??
			'none';
}
