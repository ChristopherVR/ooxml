/**
 * A pasted table is built anew from what `table-clipboard.ts` read: only what the readers of
 * `ooxml-core/docx/ui` clipboard/table-data know comes through, however it got into the slice, its
 * rows fit one grid of Word's size, and it shows what the document it goes into makes of it.
 */
import type { DocumentModel } from 'ooxml-core/docx';
import {
	controlFromData,
	isSharedDocument,
	MAX_TABLE_COLUMNS,
	pastedTable,
	readClipboardCell,
	readClipboardRow,
	readClipboardTable,
	RESTRUCTURE_TABLE_META,
	tableCellViews,
} from 'ooxml-core/docx/ui';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import { Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { cellFormatAttrs, rowFormatAttrs, tableFormatAttrs } from './table-model-adapter';
import { schema } from './schema';
import { cellData, spanOf, tableData } from './table-clipboard';

/** The control around a cell, as far as it is one: a slice can hold anything. */
const controlOf = ({ attrs }: Node) =>
	attrs.contentControl ? controlFromData(JSON.stringify(attrs.contentControl), 'cell') : undefined;

/** Unique in every copy of a shared document. */
const newId = () =>
	`dve-paste-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;

/** Tables in tables that are pasted; browsers fail to lay out many more. */
const MAX_NESTED = 20;

function settledTable(node: Node, model: DocumentModel, depth: number): Node {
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
			contentControl: node.attrs.contentControl,
			outerContentControls: node.attrs.outerContentControls,
			structureEditable: plain && !depth,
			restructurable: !plain || depth > 0,
		},
		tableCellViews(table, tableStyles, theme).map((views, index) =>
			nodes.tableRow!.create(
				rowFormatAttrs(table.rowProperties?.[index]),
				views.map(({ cell, colspan, rowspan, attrs }) => {
					const content = settledContent(sources.get(cell)?.content ?? [], model, depth + 1);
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
							// What the cell is known by, whatever comes before its text.
							sourceCellKey: content.find(({ type }) => type === nodes.paragraph)?.attrs.id ?? '',
						},
						content,
					);
				}),
			),
		),
	);
}

/** The content of a cell, whose first paragraph has the id that names it. */
function settledContent(content: readonly Node[], model: DocumentModel, depth: number): Node[] {
	const { paragraph } = schema.nodes;
	const first = content.find(({ type }) => type === paragraph);
	const nodes = settledFragment(Fragment.from(content), model, depth).content;
	if (!nodes.length) return [paragraph.create({ id: newId() })];
	return nodes.map((node) =>
		node === first
			? paragraph.create({ ...node.attrs, id: newId() }, node.content, node.marks)
			: node,
	);
}

/** The text of a table that is too deep in others, without the table. */
const withoutTables = (nodes: readonly Node[]): Node[] =>
	nodes.flatMap((node) => (/^table/.test(node.type.name) ? withoutTables(node.children) : node));

/** `depth`: how many tables the fragment is in. */
function settledFragment(fragment: Fragment, model: DocumentModel, depth: number): Fragment {
	let changed = false;
	const nodes = fragment.content.flatMap((node) => {
		if (node.type.name !== 'table') return node;
		changed = true;
		return depth < MAX_NESTED ? settledTable(node, model, depth) : withoutTables([node]);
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
	const isTable = (node: Node | null | undefined) => node?.type.name === 'table';
	const { parent } = $to;
	const after =
		isTable(lastChild) &&
		parent.isTextblock &&
		($from.parentOffset > 0 || $to.parentOffset === parent.content.size) &&
		parent.type.create({ ...parent.attrs, id: '' });
	const around = Array.from({ length: $from.depth }, (_, at) => $from.node(at)).filter(isTable);
	const content = settledFragment(slice.content, model, around.length);
	return new Slice(
		after ? content.addToEnd(after) : content,
		isTable(firstChild) ? 0 : slice.openStart,
		after ? 1 : isTable(lastChild) ? 0 : slice.openEnd,
	);
}

/**
 * Pastes a table, or paragraphs where the table has merged cells, into a cell: false leaves the paste
 * to the editor. That would put a table which starts the slice outside of the cell and take the
 * cell away, and may add nothing to a table with merged cells. In a shared document others may be
 * editing those.
 */
export function pasteBlocksInCell(view: EditorView, slice: Slice): boolean {
	const { state } = view;
	const { $from, $to } = state.selection;
	const around = Array.from({ length: $from.sharedDepth($to.pos) + 1 }, (_, at) => $from.node(at));
	const parts = around.map(({ type }) => type.name).filter((name) => name.startsWith('table'));
	const inCell = parts.at(-1) === 'tableCell';
	const isTable = ({ type }: Node) => type.name === 'table';
	const { content: children } = slice.content;
	const locked = around.some((node) => isTable(node) && node.attrs.structureEditable === false);
	if (
		!inCell ||
		!$from.parent.inlineContent ||
		!$to.parent.inlineContent ||
		!(children.some(isTable) || (locked && children.length > 1)) ||
		(locked && isSharedDocument(state))
	)
		return false;
	const { tr } = state;
	// A table, or a whole paragraph, at the start of a paragraph leaves no empty one before it.
	const isWhole = isTable(children[0]!) || !slice.openStart;
	const before = isWhole && !$from.parentOffset ? $from.before() : $from.pos;
	const empty = $from.pos === $to.pos;
	if (empty && before < $from.pos && !slice.openEnd) tr.insert(before, slice.content);
	else tr.replace(before, $to.pos, slice);
	const end = tr.doc.resolve(tr.mapping.map($to.pos));
	tr.setSelection(Selection.near(end, end.parent.inlineContent ? 1 : -1))
		.scrollIntoView()
		.setMeta('paste', true)
		.setMeta('uiEvent', 'paste');
	if (locked) tr.setMeta(RESTRUCTURE_TABLE_META, true);
	view.dispatch(tr);
	return true;
}
