/**
 * A pasted table is built anew from what `table-clipboard.ts` read: only what the readers of
 * `ooxml-core/docx` clipboard/table-data know comes through, however it got into the slice, its
 * rows fit one grid of Word's size, and it shows what the document it goes into makes of it.
 */
import {
	readClipboardCell,
	readClipboardRow,
	readClipboardTable,
	pastedTable,
	type DocumentModel,
} from 'ooxml-core/docx';
import {
	controlFromData,
	isSharedDocument,
	MAX_TABLE_COLUMNS,
	RESTRUCTURE_TABLE_META,
	tableCellViews,
} from 'ooxml-core/docx/ui';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import type { Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { cellFormatAttrs, rowFormatAttrs, tableFormatAttrs } from './table-model-adapter';
import { cellData, spanOf, tableData } from './table-clipboard';

/** The control around a cell, as far as it is one: a slice can hold anything. */
const controlOf = ({ attrs }: Node) =>
	attrs.contentControl ? controlFromData(JSON.stringify(attrs.contentControl), 'cell') : undefined;

/** Unique in every copy of a shared document. */
const newId = () =>
	`dve-paste-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;

function settledTable(node: Node, model: DocumentModel, nested: boolean): Node {
	const { nodes } = node.type.schema;
	const { tableStyles, theme } = model;
	const { table, sources, plain } = pastedTable(
		newId(),
		readClipboardTable(tableData(node.attrs)),
		node.children.map((row) => ({
			data: readClipboardRow(row.attrs.properties),
			cells: row.children.map((cell) => ({
				data: readClipboardCell(cellData(cell.attrs)),
				colSpan: Math.min(MAX_TABLE_COLUMNS, spanOf(cell.attrs.colspan)),
				rowSpan: spanOf(cell.attrs.rowspan),
				contentControl: controlOf(cell),
				content: cell.children,
			})),
		})),
		tableStyles,
	);
	return nodes.table!.create(
		{
			...tableFormatAttrs(table, tableStyles, theme),
			id: table.id,
			structureEditable: plain && !nested,
			restructurable: !plain || nested,
		},
		tableCellViews(table, tableStyles, theme).map((views, index) =>
			nodes.tableRow!.create(
				rowFormatAttrs(table.rowProperties?.[index]),
				views.map(({ cell, colspan, rowspan, attrs }) => {
					const content = sources.get(cell)?.content;
					return nodes.tableCell!.create(
						{
							...cellFormatAttrs(cell, attrs),
							shadingEdited: Boolean(cell.shadingFill),
							colspan,
							rowspan,
							// The cells it runs through need names of their own before the text has them.
							continueKeys:
								rowspan > 1 ? JSON.stringify(Array.from({ length: rowspan - 1 }, newId)) : null,
							contentControl: cell.contentControl ?? null,
						},
						content?.length
							? settledFragment(Fragment.from(content), model, true)
							: nodes.paragraph!.create(),
					);
				}),
			),
		),
	);
}

function settledFragment(fragment: Fragment, model: DocumentModel, nested = false): Fragment {
	let changed = false;
	const nodes = fragment.content.map((node) => {
		if (node.type.name !== 'table') return node;
		changed = true;
		return settledTable(node, model, nested);
	});
	return changed ? Fragment.from(nodes) : fragment;
}

/**
 * The text of a slice cut from one cell: what is copied in this editor from within a cell brings
 * the cell, row and table around it, which stay where they were.
 */
function withoutCell(slice: Slice): Slice {
	const table = slice.content.childCount === 1 ? slice.content.firstChild : null;
	const row = table?.type.name === 'table' && table.childCount === 1 ? table.firstChild : null;
	return row?.childCount === 1 && slice.openStart > 2 && slice.openEnd > 2
		? withoutCell(new Slice(row.firstChild!.content, slice.openStart - 3, slice.openEnd - 3))
		: slice;
}

/**
 * The slice with its tables as this document can show, edit and save them. A table is pasted
 * whole, like in Word, not joined to the text at the cursor: only what `copiedHere` can be text
 * from within a cell. The paragraph it is pasted into goes on after the table, as one of its own.
 */
export function settlePastedTables(
	pasted: Slice,
	model: DocumentModel,
	copiedHere: boolean,
	{ $from, $to }: Selection,
): Slice {
	const slice = copiedHere ? withoutCell(pasted) : pasted;
	const { firstChild, lastChild } = slice.content;
	const isTable = (node: Node | null) => node?.type.name === 'table';
	const { parent } = $to;
	const after =
		isTable(lastChild) &&
		parent.isTextblock &&
		($from.parentOffset > 0 || $to.parentOffset === parent.content.size) &&
		parent.type.create({ ...parent.attrs, id: '' });
	const content = settledFragment(slice.content, model);
	return new Slice(
		after ? content.addToEnd(after) : content,
		isTable(firstChild) ? 0 : slice.openStart,
		after ? 1 : isTable(lastChild) ? 0 : slice.openEnd,
	);
}

/**
 * Pastes a table or paragraphs into a cell of a table with merged cells, which takes no new blocks
 * from a plain edit: false leaves the paste to the editor. Others may be editing the cells of a shared table.
 */
export function pasteBlocksInCell(view: EditorView, slice: Slice): boolean {
	const { state } = view;
	const { $from, $to } = state.selection;
	const depth = $from.sharedDepth($to.pos);
	const locked = Array.from({ length: depth + 1 }, (_, level) => $from.node(level)).some(
		({ type, attrs }) => type.name === 'table' && attrs.structureEditable === false,
	);
	if (
		!locked ||
		!$from.node(depth).inlineContent ||
		isSharedDocument(state) ||
		(slice.content.childCount < 2 && slice.content.firstChild?.type.name !== 'table')
	)
		return false;
	view.dispatch(
		state.tr
			.replaceSelection(slice)
			.scrollIntoView()
			.setMeta(RESTRUCTURE_TABLE_META, true)
			.setMeta('paste', true)
			.setMeta('uiEvent', 'paste'),
	);
	return true;
}
