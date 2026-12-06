import { afterEach, describe, expect, it } from 'vitest';
import { history, undo } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { createDocument, newChartImage, newDocxChart } from 'ooxml-core/docx';
import { insertChartImage, selectedChart } from 'ooxml-core/docx/ui';
import type { OfficeUiGallery } from '../ribbon/gallery';
import { applySelectedChartDesign } from './chart-commands';
import { chartDesignPick, syncChartDesignGalleries } from './chart-design-galleries';
import { buildChartDesignPanel } from './chart-design-ribbon';
import { modelToDoc } from './model-adapter';
/** The Chart Design tab's panel, built as the ribbon builds it. */
function chartDesignPanel(): HTMLElement {
	const panel = document.createElement('div');
	panel.dataset.ribbonTab = 'chart-design';
	buildChartDesignPanel(panel);
	document.body.append(panel);
	return panel;
}

function editorWithChart(target?: Parameters<typeof newDocxChart>[0]) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Hello' }] }];
	const doc = modelToDoc(model);
	const host = document.createElement('div');
	document.body.append(host);
	const view = new EditorView(host, {
		state: EditorState.create({
			doc,
			selection: TextSelection.create(doc, 6),
			plugins: [history()],
		}),
	});
	view.dispatch(insertChartImage(view.state, newChartImage(newDocxChart(target)))!);
	return view;
}

const galleryOf = (root: HTMLElement, kind: string) =>
	root.querySelector<OfficeUiGallery>(`[data-chart-gallery="${kind}"]`)!;

const appliedIds = (gallery: OfficeUiGallery) =>
	gallery.state!.sections.flatMap((section) =>
		section.items.filter((item) => item.applied).map((item) => item.id),
	);

afterEach(() => {
	document.body.replaceChildren();
});

describe('the Chart Design galleries in Word', () => {
	it('mounts Quick Layout, Change Colors and Chart Styles on the tab', () => {
		const panel = chartDesignPanel();
		for (const kind of ['layouts', 'colors', 'styles'])
			expect(galleryOf(panel, kind).tagName).toBe('OFFICE-UI-GALLERY');
	});

	it('fills the galleries for the selected chart and applies picks as one undo step each', () => {
		const view = editorWithChart();
		const panel = chartDesignPanel();
		syncChartDesignGalleries(panel, selectedChart(view.state)?.chart, true, undefined);
		const styles = galleryOf(panel, 'styles');
		expect(styles.state?.label).toBe('Chart Styles');
		expect(styles.state?.disabled).toBe(false);
		expect(galleryOf(panel, 'colors').state?.sections.map((s) => s.title)).toEqual([
			'Colorful',
			'Monochromatic',
		]);
		expect(appliedIds(galleryOf(panel, 'colors'))).toEqual(['10']);
		expect(galleryOf(panel, 'layouts').state?.sections[0]?.items[4]?.label).toBe('Layout 5');

		expect(applySelectedChartDesign(view, 'styles', 'pastel')).toBe(true);
		expect(applySelectedChartDesign(view, 'colors', '14')).toBe(true);
		expect(applySelectedChartDesign(view, 'layouts', 'layout5')).toBe(true);
		const chart = selectedChart(view.state)!.chart;
		expect(chart.colorPalette).toBe(14);
		syncChartDesignGalleries(panel, chart, true, undefined);
		expect(appliedIds(galleryOf(panel, 'colors'))).toEqual(['14']);
		expect(appliedIds(galleryOf(panel, 'layouts'))).toEqual(['layout5']);

		undo(view.state, view.dispatch);
		expect(selectedChart(view.state)?.chart.colorPalette).toBe(14);
		expect(selectedChart(view.state)?.chart.chartSpace?.plotArea.dataTable).toBeUndefined();
	});

	it('disables Quick Layout for a chart it does not apply to, and every gallery when read-only', () => {
		const view = editorWithChart({ kind: 'pie' });
		const panel = chartDesignPanel();
		const chart = selectedChart(view.state)!.chart;
		syncChartDesignGalleries(panel, chart, true, undefined);
		expect(galleryOf(panel, 'layouts').state?.disabled).toBe(true);
		expect(galleryOf(panel, 'styles').state?.disabled).toBe(false);
		syncChartDesignGalleries(panel, chart, false, undefined);
		expect(galleryOf(panel, 'styles').state?.disabled).toBe(true);
	});

	it('maps gallery items onto core picks', () => {
		expect(chartDesignPick('styles', 'pastel')).toEqual({ kind: 'stylePreset', preset: 'pastel' });
		expect(chartDesignPick('colors', '12')).toEqual({ kind: 'colorPalette', palette: 12 });
		expect(chartDesignPick('layouts', 'layout3')).toEqual({ kind: 'quickLayout', layout: 3 });
		expect(chartDesignPick('layouts', 'nope')).toBeUndefined();
	});
});
