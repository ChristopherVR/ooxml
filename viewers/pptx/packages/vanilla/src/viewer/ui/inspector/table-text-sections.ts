import { selectionTarget } from 'ooxml-ui/pptx';
import { TABLE_TEXT_SECTIONS } from 'ooxml-ui/pptx/render/inspector/table-text-fields';
import type { PptxElement } from 'pptx-viewer-core';

import type { Translator } from '../../i18n';
import { createInspectorFields } from './inspector-fields';
import type { InspectorHandlers, InspectorState } from './types';

/** The Font and Paragraph fields of a whole table, shown while a table is selected. */
export interface TableTextSections {
	font: HTMLElement;
	paragraph: HTMLElement;
	update(state: InspectorState): void;
}

export function createTableTextSections(
	doc: Document,
	t: Translator,
	handlers: InspectorHandlers,
): TableTextSections {
	const fields = (part: 'font' | 'paragraph') =>
		createInspectorFields(doc, t, {
			sections: TABLE_TEXT_SECTIONS[part],
			onPatch: (patch) => handlers.patchSelectedElement(patch),
			onColorCommit: (hex) => handlers.pushRecentColor(hex),
		});
	const parts = [fields('font'), fields('paragraph')] as const;
	return {
		font: parts[0].el,
		paragraph: parts[1].el,
		update(state) {
			const element = state.selectedElement;
			for (const part of parts) {
				part.el.hidden = element?.type !== 'table';
				if (element?.type === 'table') {
					const target = selectionTarget<PptxElement>(element, state.selection ?? [], (other) =>
						other.type === 'table' ? other : undefined,
					);
					part.update(target, false, element.id);
				}
			}
		},
	};
}
