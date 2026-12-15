import { html, render } from 'lit';
import type { PptxChartData } from 'ooxml-core/pptx';
import { defineChartPicker, type OfficeUiChartPicker } from '../../dialog/chart-picker';
import { createInsertDialogFrame } from '../../dialog/insert-dialog-frame';
import { defineCheckbox } from '../../form/checkbox';
import { chartFilterItems } from '../render/chart-quick-actions';
import { hideChartSeries, restoreFilteredSeries } from '../render/chart-ext-editor-actions';
import {
	designChartChoices,
	canFilterChartData,
	designChartType,
	changeDesignChartType,
} from '../render/chart-design';
import { insertChartPreviewSvg } from '../render/insert-chart-preview';
import type { ContextualControls, ContextualFields } from './contextual-ribbon-fields';
import { configureChartPicker } from './insert-chart-dialog';
import { definePptxChartDataSheet, type ChartDataSheetChangeEvent } from './chart-data-sheet';

/** The picker and sheet edit a local draft. Only OK writes to the original slide. */
export function openChartDesignDialog(
	context: ContextualControls,
	signal: AbortSignal,
	action: 'selectData' | 'editData' | 'changeChartType',
	label: string,
	{ text }: ContextualFields,
	data: PptxChartData,
	commit: (next: PptxChartData) => void,
) {
	const { host, state } = context;
	const doc = host.ownerDocument;
	const registry = doc.defaultView!.customElements;
	const body = doc.createElement('div');
	body.style.cssText = 'display:grid;gap:12px;min-width:0;grid-template-columns:minmax(0,1fr)';
	let draft = data;
	const close = () => {
		if (!signal.aborted) context.close();
	};
	const frame = createInsertDialogFrame(
		host.closest<HTMLElement>('[data-pptx-editor-chrome]') ?? host,
		body,
		() => {
			if (signal.aborted) return;
			close();
			commit(draft);
		},
		close,
	);
	signal.addEventListener(
		'abort',
		() => {
			frame.dialog.close();
			frame.dialog.remove();
		},
		{ once: true },
	);
	frame.dialog.dataset.chartDesign = action;
	const sync = () =>
		frame.sync(
			label,
			text('pptx.common.close', 'Close'),
			text('pptx.common.cancel', 'Cancel'),
			text('pptx.common.ok', 'OK'),
			// An edited cell commits on blur when the user clicks OK.
			action !== 'changeChartType' || draft !== data,
		);

	if (action === 'changeChartType') {
		defineChartPicker(registry);
		const picker = doc.createElement('office-ui-chart-picker') as OfficeUiChartPicker;
		picker.changeOnly = true;
		configureChartPicker(picker, designChartChoices(data), text);
		picker.value = {
			type: designChartType(data),
			grouping: data.grouping ?? 'clustered',
			title: data.title ?? '',
		};
		picker.drawPreview = (choice, size, tile) =>
			insertChartPreviewSvg(
				doc,
				choice,
				size,
				tile,
				state.translate,
				tile ? undefined : changeDesignChartType(data, choice),
			);
		picker.addEventListener('office-chart-change', () => {
			draft = changeDesignChartType(data, picker.value);
			sync();
		});
		body.append(picker);
	} else {
		definePptxChartDataSheet(registry);
		defineCheckbox(registry);
		const sheet = doc.createElement('pptx-ui-chart-data-sheet');
		const list = doc.createElement('div');
		list.setAttribute('role', 'group');
		list.setAttribute('aria-label', text('pptx.chart.series', 'Series'));
		list.style.cssText = 'display:flex;flex-wrap:wrap;gap:8px 16px;max-height:8rem;overflow:auto';
		const canSelect = action === 'selectData' && canFilterChartData(data);
		if (canSelect) {
			const hint = doc.createElement('div');
			hint.textContent = text(
				'pptx.chart.selectSeries',
				'Select the series to display in the chart.',
			);
			body.append(hint, list);
		}
		body.append(sheet);
		const showSheet = () => {
			sheet.state = {
				chartData: draft,
				canEdit: true,
				translate: state.translate,
				followDataPoint: state.followDataPoint ?? true,
			};
		};
		const filters = () => {
			if (!canSelect) return;
			// Keep the checkbox under the pointer when a sheet cell commits on blur.
			render(
				chartFilterItems(draft).series.map(
					(row) =>
						html` <label style="display:flex;gap:6px;align-items:center;overflow-wrap:anywhere">
							<office-ui-checkbox
								.checked=${row.visible}
								.disabled=${row.visible && draft.series.length <= 1}
								aria-label=${row.name}
								@change=${() => {
									const next =
										row.seriesIndex !== undefined
											? hideChartSeries(draft, row.seriesIndex)
											: restoreFilteredSeries(draft, row.filteredIndex!);
									if (next) draft = next;
									showSheet();
									filters();
									sync();
								}}
							></office-ui-checkbox
							>${row.name}
						</label>`,
				),
				list,
			);
		};
		sheet.addEventListener('pptx-chart-data-change', (event) => {
			draft = (event as ChartDataSheetChangeEvent).detail.chartData;
			filters();
			sync();
		});
		showSheet();
		filters();
	}
	sync();
	frame.dialog.show();
}
