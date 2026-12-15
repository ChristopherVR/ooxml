import { html, nothing } from 'lit';
import type { ChartPptxElement, PptxChartData } from 'ooxml-core/pptx';

import { defineMenuButton } from '../../menu/menu-button';
import { defineMenuItem } from '../../menu/menu-item';
import { chartElementItems } from '../render/chart-quick-actions';
import {
	applyChartElementToggle,
	type ChartQuickElementKey,
} from '../render/chart-quick-action-toggles';
import { canInteractWithElement } from '../render/element-locks';
import type { ContextualControls, ContextualFields } from './contextual-ribbon-fields';

const elements: Record<ChartQuickElementKey, [string, string]> = {
	title: ['pptx.chart.designTitle', 'Chart Title'],
	legend: ['pptx.chart.designLegend', 'Legend'],
	gridlines: ['pptx.chart.designGridlines', 'Gridlines'],
	dataLabels: ['pptx.chart.designLabels', 'Data Labels'],
	axes: ['pptx.chart.quickAxes', 'Axes'],
	axisTitles: ['pptx.chart.quickAxisTitles', 'Axis Titles'],
};

export function renderChartDesignControls(
	context: ContextualControls,
	fields: ContextualFields,
	chart: ChartPptxElement,
) {
	const { group, state } = context;
	const { text, patch, available, unavailable } = fields;
	const data = chart.chartData;
	const ids = state.selectedIds;
	const editable =
		available &&
		canInteractWithElement(chart, 'drilldown') &&
		(!ids?.length || (ids.length === 1 && ids[0] === chart.id));
	const reason = !editable
		? unavailable
		: !data
			? text('pptx.chart.noEditableData', 'This chart has no editable data.')
			: undefined;
	const commit = (next: PptxChartData) => {
		if (!reason && next !== data) patch({ chartData: next });
	};
	if (group === 'chartDesign.chartLayouts') {
		const registry = context.host.ownerDocument.defaultView?.customElements;
		defineMenuButton(registry);
		defineMenuItem(registry);
		const label = text('pptx.chart.addElement', 'Add Chart Element');
		const items = data ? chartElementItems(data) : [];
		return html`<office-ui-menu-button
			data-ribbon-control="chartDesign.chartLayouts.addChartElement"
			label=${label}
			variant="stacked"
			icon="pptx:chart"
			title=${reason ?? label}
			?disabled=${!!reason}
			@office-command=${(event: CustomEvent<{ command: string }>) => {
				const item = items.find((entry) => entry.key === event.detail.command);
				if (!item || !data || reason) return;
				const next = applyChartElementToggle(data, item.key, !item.checked);
				// A previously untitled chart needs text as well as a visible title box.
				if (item.key === 'title' && !item.checked && !next.title)
					next.title = text(...elements.title);
				commit(next);
			}}
			>${items.map(
				(item) =>
					html`<office-ui-menu-item
						command=${item.key}
						label=${text(...elements[item.key])}
						checked=${String(item.checked)}
					></office-ui-menu-item>`,
			)}</office-ui-menu-button
		>`;
	}

	const button = (
		action: 'selectData' | 'editData' | 'changeChartType',
		label: string,
		icon: string,
	) => {
		const disabled =
			reason ??
			(action === 'changeChartType' && !canInteractWithElement(chart, 'changeShapeType')
				? unavailable
				: undefined);
		return html`<pptx-ui-ribbon-command
			data-ribbon-control=${`${group}.${action}`}
			label=${label}
			icon=${icon}
			title=${disabled ?? label}
			?disabled=${!!disabled}
			aria-description=${disabled ?? nothing}
			@command-request=${async () => {
				if (disabled || !data) return;
				const signal = context.begin();
				const { openChartDesignDialog } = await import('./chart-design-dialog');
				if (signal.aborted) return;
				openChartDesignDialog(context, signal, action, label, fields, data, commit);
			}}
		></pptx-ui-ribbon-command>`;
	};
	if (group === 'chartDesign.type')
		return button('changeChartType', text('pptx.chart.changeType', 'Change Chart Type'), 'chart');
	return html`${button('selectData', text('pptx.chart.selectData', 'Select Data'), 'table')}
	${button('editData', text('pptx.chart.editData', 'Edit Data'), 'pencil')}`;
}
