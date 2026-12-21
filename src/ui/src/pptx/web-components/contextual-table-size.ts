import { html } from 'lit';
import type { TablePptxElement } from 'ooxml-core/pptx';
import {
	resizeTablePatch,
	tableAspectLocked,
	tableSizeLimits,
} from 'ooxml-core/pptx/editor/render/table-size';

import type { ContextualFields } from './contextual-ribbon-fields';

/** Table Layout > Table Size: Height, Width and Lock Aspect Ratio of the whole table. */
export function renderTableSizeControls(fields: ContextualFields, table: TablePptxElement) {
	const { text, number, toggle, patch, unavailable } = fields;
	const side = (axis: 'height' | 'width', label: string) => {
		const limits = tableSizeLimits(table, axis);
		return number(
			axis,
			label,
			table[axis],
			limits?.min ?? 0,
			limits?.max ?? 0,
			'any',
			(value) => {
				const change = resizeTablePatch(table, axis, value);
				if (change) patch(change);
			},
			limits ? undefined : unavailable,
		);
	};
	return html`<div class="contextual-fields" data-ribbon-control="tableLayout.tableSize.size">
		${side('height', text('pptx.arrange.height', 'Height'))}
		${side('width', text('pptx.arrange.width', 'Width'))}
		${toggle(
			'lockAspectRatio',
			text('pptx.gallery.tableLayout.lockAspectRatio', 'Lock Aspect Ratio'),
			tableAspectLocked(table),
			(checked) => patch({ locks: { ...table.locks, noChangeAspect: checked } }),
		)}
	</div>`;
}
