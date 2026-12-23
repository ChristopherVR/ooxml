/**
 * The Format pane's Font and Paragraph sections for a whole table: what the
 * Home tab applies to a selected table frame, as field descriptors every
 * binding draws with its one generic renderer. A change reaches every run of
 * every cell; the fields show the first cell's format, as the ribbon does.
 *
 * The descriptors read the element and write a described patch, so a
 * multi-selection of tables (or of tables and shapes) follows it.
 *
 * Spacing and indents are a text box's own fields ({@link tableParagraphSections}). They read and
 * change the selected cells, or every cell while none is selected.
 *
 * @module render/inspector/table-text-fields
 */
import { normalizeHexColor } from 'ooxml-core/color';
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import type { TableCellRef } from 'ooxml-core/pptx/editor/render/table-cells-text-style';

import { tableCellsTextFormat, targetCells } from '../table-cells-format';
import { COMMON_FONT_FAMILIES } from '../text-format-presets';
import { describeFormatPatch } from './format-change';
import { formatEditPatch } from './format-fan-out';
import type { InspectorFieldDescriptor, InspectorSectionDescriptor } from './inspector-field-model';
import { textStyleTarget, withOtherTargets } from './mixed-target';
import { PARAGRAPH_SPACING_SECTION } from './paragraph-fields';
import type { ParagraphFieldsSection, ParagraphFieldsTarget } from './paragraph-fields';
import { TABLE_CELL_TEXT_SECTION } from './table-cell-fields';
import { tableParagraphLayout, tableTextStyleOf, tableTextStylePatch } from './table-text-style';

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

/** A text box's spacing and indents. A cell has no direction switch yet. */
const EVERY_CELL_SPACING: ParagraphFieldsSection = {
	id: 'tableParagraphSpacing',
	fields: PARAGRAPH_SPACING_SECTION.fields
		.filter((field) => field.id !== 'rtl')
		.map((field) => ({ ...field, testId: `table-${field.testId}` })),
};
/** Under the title of the alignment above it, which is about every cell. */
const EVERY_CELL: readonly ParagraphFieldsSection[] = [EVERY_CELL_SPACING];
const SELECTED_CELLS: readonly ParagraphFieldsSection[] = [
	{ ...EVERY_CELL_SPACING, labelKey: 'pptx.formatPane.selectedCells' },
];

type Cells = readonly TableCellRef[] | undefined;

/** The spacing and indent fields of a table, titled when they are about the selected cells only. */
export const tableParagraphSections = (cells: Cells): readonly ParagraphFieldsSection[] =>
	cells?.length ? SELECTED_CELLS : EVERY_CELL;

/**
 * What those fields read: the first paragraph of the cells, with the others beside it, so one they
 * disagree on is empty. For another selected element that is no table, its own text style.
 */
export function tableParagraphTarget(element: PptxElement, cells?: Cells): ParagraphFieldsTarget {
	if (element.type !== 'table') {
		return textStyleTarget(element);
	}
	const layouts = new Map<string, TextStyle>();
	for (const { row, col } of targetCells(element, cells)) {
		const cell = element.tableData?.rows[row]?.cells[col];
		// An empty cell says nothing of its paragraph, so it does not disagree with the others.
		if (cell && !cell.hMerge && !cell.vMerge && (cell.text || cell.paragraphs)) {
			for (const paragraph of cell.paragraphs?.length ? cell.paragraphs : [{}]) {
				const layout = tableParagraphLayout(paragraph);
				layouts.set(JSON.stringify(layout), layout);
			}
		}
	}
	const [first = {}, ...others] = layouts.values();
	return withOtherTargets(first, others);
}

/** Their change on the cells, described so the rest of a selection follows it. */
export const tableParagraphPatch = (
	element: PptxElement,
	cells: Cells,
	change: Partial<TextStyle>,
): Partial<PptxElement> =>
	describeFormatPatch(tableTextStylePatch(element, change, cells), { textStyle: change });
