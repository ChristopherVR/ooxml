/**
 * The Format pane's Font and Paragraph sections for a whole table: what the
 * Home tab applies to a selected table frame, as field descriptors every
 * binding draws with its one generic renderer. A change reaches every run of
 * every cell; the fields show the first cell's format, as the ribbon does.
 *
 * The descriptors read the element and write a described patch, so a
 * multi-selection of tables (or of tables and shapes) follows it.
 *
 * @module render/inspector/table-text-fields
 */
import { normalizeHexColor } from 'ooxml-core/color';
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';

import { tableCellsTextFormat } from '../table-cells-format';
import { COMMON_FONT_FAMILIES } from '../text-format-presets';
import { formatEditPatch } from './format-fan-out';
import type { InspectorFieldDescriptor, InspectorSectionDescriptor } from './inspector-field-model';
import { TABLE_CELL_TEXT_SECTION } from './table-cell-fields';
import { tableTextStyleOf } from './table-text-style';

export type TableTextSection = InspectorSectionDescriptor<PptxElement, Partial<PptxElement>>;
type TableTextField = InspectorFieldDescriptor<PptxElement, Partial<PptxElement>>;

/** The size a cell's text shows when it carries none (PowerPoint's table default). */
const DEFAULT_FONT_SIZE = 18;
/** Points to model pixels, what a `TextStyle` holds. */
const PX_PER_PT = 96 / 72;

const formatOf = (element: PptxElement) =>
	element.type === 'table' ? tableCellsTextFormat(element) : undefined;
const write = (element: PptxElement, textStyle: Partial<TextStyle>) =>
	formatEditPatch(element, { textStyle });

function emphasis(
	id: 'bold' | 'italic' | 'underline' | 'strikethrough',
	labelKey: string,
): TableTextField {
	return {
		id,
		kind: 'toggle',
		labelKey,
		testId: `table-text-${id}`,
		read: (element) => formatOf(element)?.[id] === true,
		write: (element, value) => write(element, { [id]: value === true }),
	};
}

const FONT: TableTextSection = {
	id: 'tableTextFont',
	labelKey: 'pptx.formatPane.wholeTable',
	fields: [
		{
			id: 'fontFamily',
			kind: 'select',
			labelKey: 'pptx.textPanel.font',
			wide: true,
			testId: 'table-text-fontFamily',
			optionsOf: (element) => {
				const own = formatOf(element)?.fontFamily;
				const names = own ? new Set([own, ...COMMON_FONT_FAMILIES]) : COMMON_FONT_FAMILIES;
				return [
					// Shown while the cells take the table's font; picking it changes nothing.
					...(own ? [] : [{ value: '', labelKey: 'pptx.textPanel.default' }]),
					...[...names].map((name) => ({ value: name, labelKey: '', label: name })),
				];
			},
			read: (element) => formatOf(element)?.fontFamily ?? '',
			write: (element, value) => write(element, { fontFamily: String(value) }),
		},
		{
			id: 'fontSize',
			kind: 'number',
			labelKey: 'pptx.table.fontSize',
			min: 1,
			max: 400,
			step: 1,
			unit: 'pt',
			testId: 'table-text-fontSize',
			read: (element) => formatOf(element)?.fontSize ?? DEFAULT_FONT_SIZE,
			write: (element, value) => write(element, { fontSize: Number(value) * PX_PER_PT }),
		},
		{
			id: 'color',
			kind: 'color',
			labelKey: 'pptx.textPanel.color',
			testId: 'table-text-color',
			read: (element) => normalizeHexColor(formatOf(element)?.color, '#000000'),
			write: (element, value) => write(element, { color: String(value) }),
		},
		emphasis('bold', 'pptx.textPanel.bold'),
		emphasis('italic', 'pptx.textPanel.italic'),
		emphasis('underline', 'pptx.textPanel.underline'),
		emphasis('strikethrough', 'pptx.textPanel.strikethrough'),
	],
};

const PARAGRAPH: TableTextSection = {
	id: 'tableTextParagraph',
	labelKey: 'pptx.formatPane.wholeTable',
	fields: [
		{
			id: 'align',
			kind: 'select',
			labelKey: 'pptx.table.alignment',
			options: TABLE_CELL_TEXT_SECTION.fields.find((field) => field.id === 'align')?.options ?? [],
			testId: 'table-text-align',
			read: (element) => tableTextStyleOf(element)?.align ?? 'left',
			write: (element, value) => write(element, { align: String(value) as TextStyle['align'] }),
		},
	],
};

/** What each Format pane text section draws for a table. */
export const TABLE_TEXT_SECTIONS: Readonly<
	Record<'font' | 'paragraph', readonly TableTextSection[]>
> = { font: [FONT], paragraph: [PARAGRAPH] };
