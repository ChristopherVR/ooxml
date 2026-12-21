import { html, nothing } from 'lit';
import { canInteractWithElement } from '../render/element-locks';
import { shouldShowAccessibilitySection } from '../render/element-non-visual-description';
import { quarterTurnPatch } from '../render/ribbon-drawing-arrange';
import { renderChartDesignControls } from './contextual-chart-design';
import { renderShapeSizeControls } from './contextual-shape-size';
import { renderTableSizeControls } from './contextual-table-size';
import { renderMediaControls } from './contextual-media-ribbon';
import { renderSmartArtControls } from './contextual-smartart-ribbon';
import { renderSmartArtDesignControls } from './contextual-smartart-design';
import { ribbonFields } from './contextual-ribbon-fields';
import type { ContextualControls } from './contextual-ribbon-fields';

export type { ContextualControls };

export function renderContextualControls(context: ContextualControls) {
	const element = context.state.element;
	const fields = ribbonFields(context);
	if (context.group.startsWith('chartDesign.') && element?.type === 'chart') {
		return renderChartDesignControls(context, fields, element);
	}
	if (context.group === 'shapeFormat.arrange' && element) {
		const { text, command, patch, unavailable } = fields;
		const reason = canInteractWithElement(element, 'rotate') ? undefined : unavailable;
		const selectionPane = context.state.selectionPane;
		return html`<div class="contextual-fields">
			${command('rotateRight', text('pptx.pictureFormat.rotateRight', 'Rotate Right 90°'), () => patch(quarterTurnPatch(element, true)), reason, 'rotate-right')}
			${command('rotateLeft', text('pptx.pictureFormat.rotateLeft', 'Rotate Left 90°'), () => patch(quarterTurnPatch(element, false)), reason, 'rotate-left')}
			${selectionPane ? command('selectionPane', text('pptx.selectionPane.title', 'Selection Pane'), selectionPane, undefined, 'list') : nothing}
		</div>`;
	}
	if (context.group === 'tableLayout.tableSize' && element?.type === 'table') {
		return renderTableSizeControls(fields, element);
	}
	if (context.group === 'tableLayout.arrange') {
		const { text, command } = fields;
		const selectionPane = context.state.selectionPane;
		return html`<div class="contextual-fields" data-ribbon-control="tableLayout.arrange.arrange">
			${selectionPane ? command('selectionPane', text('pptx.selectionPane.title', 'Selection Pane'), selectionPane, undefined, 'list') : nothing}
		</div>`;
	}
	if (context.group === 'shapeFormat.size' && element) {
		return html`<div class="contextual-fields"
			>${renderShapeSizeControls(context, fields, element)}</div
		>`;
	}
	if (context.group === 'shapeFormat.accessibility' && element) {
		const { altText, selectedIds } = context.state;
		const { command, text, unavailable } = fields;
		const singleSelection =
			!selectedIds?.length || (selectedIds.length === 1 && selectedIds[0] === element.id);
		const reason =
			altText && singleSelection && shouldShowAccessibilitySection(element)
				? undefined
				: unavailable;
		return html`<div class="contextual-fields">
			${command('altText', text('pptx.formatPane.altText', 'Alt Text'), () => altText?.('altText'), reason)}
		</div>`;
	}
	const controls =
		element?.type === 'media'
			? renderMediaControls(context, fields, element)
			: element?.type === 'smartArt'
				? context.group === 'smartArtDesign.createGraphic'
					? renderSmartArtDesignControls(context, fields, element)
					: renderSmartArtControls(context, fields, element)
				: nothing;
	return html`<div class="contextual-fields">${controls}</div>`;
}
