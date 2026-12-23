import { selectionTarget } from 'ooxml-ui/pptx';
import {
	TABLE_TEXT_SECTIONS,
	tableParagraphPatch,
	tableParagraphSections,
	tableParagraphTarget,
} from 'ooxml-ui/pptx/render/inspector/table-text-fields';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';

import { selectedCells } from '../../editor/editor-table-text-format';
import type { Translator } from '../../i18n';
import { createEl } from '../../render';
import { createInspectorFields } from './inspector-fields';
import type { InspectorHandlers, InspectorState } from './types';

/**
 * The Font and Paragraph fields of a whole table, shown while a table is selected; its spacing and
 * indents are about the selected cells, or every cell without any.
 */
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
	let table: PptxElement | undefined;
	let cells: ReturnType<typeof selectedCells>;
	const spacing = createInspectorFields(doc, t, {
		sections: () => tableParagraphSections(cells),
		onPatch: (change: Partial<TextStyle>) => {
			if (table) {
				handlers.patchSelectedElement(tableParagraphPatch(table, cells, change));
			}
		},
	});
	const font = parts[0].el;
	const paragraph = createEl(doc, 'div');
	paragraph.append(parts[1].el, spacing.el);
	return {
		font,
		paragraph,
		update(state) {
			const element = state.selectedElement;
			table = element?.type === 'table' ? element : undefined;
			font.hidden = !table;
			paragraph.hidden = !table;
			if (!table) {
				return;
			}
			cells = selectedCells(state);
			const others = state.selection ?? [];
			const target = selectionTarget<PptxElement>(table, others, (other) =>
				other.type === 'table' ? other : undefined,
			);
			for (const part of parts) {
				part.update(target, false, table.id);
			}
			const style = tableParagraphTarget(table, cells);
			spacing.update(
				selectionTarget(style, others, (other) => tableParagraphTarget(other)),
				false,
				table.id,
			);
		},
	};
}
