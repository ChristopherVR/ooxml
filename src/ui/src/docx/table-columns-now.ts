// The columns a table has on its page, for the commands and drags that keep the other ones as they
// are. Draft draws the text as wide as the page of the last section and Web Layout as the window, so
// what they show of a table with a share of the text is not always the width it has.
import { sectionsOf, textColumnTwips, type Table } from 'ooxml-core/docx';
import { sectionLayoutOf, type WordTableTools } from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import { sizedTable } from './table-resize-edit';
import { drawnColumns, drawnTableAt, SAME_WIDTH_TWIPS, type TableBorder } from './table-resize-hit';
import { gridOf } from './table-restructure';

/** Widths this close are the same one, rounded. */
const SAME_ROOM_TWIPS = 24;
const sum = (widths: readonly number[]) => widths.reduce((total, width) => total + width, 0);

/** Whether the width of a table follows from that of what it stands in. */
const takesRoom = ({ attrs }: ProseMirrorNode) =>
	Boolean(attrs.widthPercent) || (!attrs.widthTwips && attrs.tableLayout !== 'fixed');

/** The sections of the text and the one that the block at `pos` is in. */
function sectionsAt(core: EditorCore, view: EditorView, pos: number) {
	const { doc } = view.state;
	const own = sectionLayoutOf(doc);
	const sections = own.length ? own : sectionsOf(core.model);
	const order = new Map<unknown, number>();
	doc.forEach((block, _offset, index) => order.set(block.attrs.id, index));
	const block = doc.resolve(pos).index(0);
	const section =
		sections.slice(0, -1).find(({ endsAtBlockId }) => (order.get(endsAtBlockId) ?? -1) >= block) ??
		sections.at(-1)!;
	return { sections, section };
}

/**
 * The width of the text column that the table at `pos` stands in, in twips: undefined for a table in
 * a cell, in another story than the text, or in a section whose columns differ in width.
 */
export function textRoomAt(core: EditorCore, view: EditorView, pos: number): number | undefined {
	if (view !== core.view || view.state.doc.resolve(pos).depth) return undefined;
	return textColumnTwips(sectionsAt(core, view, pos).section, core.model.gutterAtTop);
}

/** Whether `element` is drawn where the text has the width that it has on its page. */
function drawnAsOnPage(core: EditorCore, view: EditorView, pos: number, element: HTMLElement) {
	if (element.closest('.dve-print-page, [data-text-box-editing]')) return true;
	if (view !== core.view || core.pages.viewMode !== 'draft') return false;
	const { sections, section } = sectionsAt(core, view, pos);
	const room = textColumnTwips(section, core.model.gutterAtTop);
	const { count, equalWidth, spacingTwips = 720 } = section.columns;
	// Draft shows the columns of a document with one section (`refreshPageStyles`).
	const columns = sections.length === 1 && equalWidth ? Math.max(1, count) : 1;
	const shown = (twipsFromPixels(core.contentWidth()) - spacingTwips * (columns - 1)) / columns;
	return room !== undefined && Math.abs(room - shown) <= SAME_ROOM_TWIPS;
}

export interface ColumnsNow {
	/** The widths of the grid columns, in twips. */
	widths: number[] | undefined;
	/** Screen pixels per layout pixel of these widths. */
	scale: number;
}

/** The columns that the table of a drawn cell has on its page; `model` is that table. */
export function columnsNow(
	core: EditorCore,
	tools: WordTableTools,
	view: EditorView,
	{ hit, scale }: Pick<TableBorder, 'hit' | 'scale'>,
	model: Table = sizedTable(hit.table),
): ColumnsNow {
	const drawn = drawnColumns(view, { hit, scale });
	const $table = view.state.doc.resolve(hit.tablePos);
	// A table in a cell follows it, up to one with a width of its own.
	const around = Array.from({ length: $table.depth }, (_, at) => $table.node(at + 1)).filter(
		({ type }) => type.name === 'table',
	);
	const room = textRoomAt(core, view, hit.tablePos);
	const { widthPercent, tableLayout } = hit.table.attrs;
	// An AutoFit table without a width is as wide as its text while there is room for that.
	const fits = tableLayout === 'autofit' && !widthPercent && drawn && room && sum(drawn) <= room;
	const saved = () => tools.savedTableColumns(model, room, core.model.tableStyles);
	if (
		drawn &&
		(fits ||
			![hit.table, ...around].every(takesRoom) ||
			drawnAsOnPage(core, view, hit.tablePos, hit.element))
	) {
		// A table that was inserted here has no grid until it is saved: then its even columns.
		const even = gridOf(hit.table) ? undefined : saved();
		const same =
			even?.length === drawn.length &&
			even.every((width, at) => Math.abs(width - drawn[at]!) <= SAME_WIDTH_TWIPS);
		return { widths: same ? even : drawn, scale };
	}
	const widths = saved() ?? drawn;
	return { widths, scale: drawn && widths ? (scale * sum(drawn)) / (sum(widths) || 1) : scale };
}

/** As `columnsNow`, for a command on the table at `pos`, which need not be drawn. */
export function columnsAt(
	core: EditorCore,
	tools: WordTableTools,
	view: EditorView,
	pos: number,
	model: Table,
): number[] | undefined {
	const print = view === core.view && core.pages.viewMode === 'print';
	const at = drawnTableAt(view, pos, print ? core.shell.printLayout?.element : undefined);
	return at
		? columnsNow(core, tools, view, at, model).widths
		: tools.savedTableColumns(model, textRoomAt(core, view, pos), core.model.tableStyles);
}
