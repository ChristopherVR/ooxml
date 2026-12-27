// Editor table node -> core model for a merged or nested table whose structure was edited. Every
// surviving cell starts from its source cell (so the writer keeps its element and any property the
// model does not hold); spans, merges, widths and the grid come from the edited node.
import type { Block, ContentControl, Paragraph, Table, TableCell } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { cellKeyOf, rowSpanOf, tableGrid } from 'ooxml-core/docx/ui';
import { gridOf, slotsOf } from './table-restructure';

const keyOf = (cell: TableCell): string => cell.paragraphs[0]?.id ?? '';

/** Whether the node's cells, spans, merges, widths or grid differ from the model's. */
export function structureChanged(node: ProseMirrorNode, prior: Table): boolean {
	const fromNode = slotsOf(node).map((row) =>
		row.map((slot) => [
			slot.key,
			slot.span,
			slot.offset ? 'continue' : Number(slot.cell.attrs.rowspan) > 1 ? 'restart' : '',
			slot.cell.attrs.widthTwips ?? null,
		]),
	);
	const layout = tableGrid(prior);
	const fromModel = prior.rows.map((row, r) =>
		row.map((cell, index) => {
			const entry = layout?.rows[r]?.[index];
			// A merge start with nothing merged into it is an ordinary cell as far as the editor sees.
			const merge =
				cell.verticalMerge === 'restart' && layout && entry && rowSpanOf(layout, entry) === 1
					? ''
					: (cell.verticalMerge ?? '');
			return [keyOf(cell), cell.gridSpan ?? 1, merge, cell.widthTwips ?? null];
		}),
	);
	// Row heights and other row properties (Distribute Rows) count too; a row's control does not.
	const rowShape = (properties: unknown) => {
		const { contentControl: _control, ...rest } = (properties ?? {}) as Record<string, unknown>;
		return rest;
	};
	const rowsFromNode: unknown[] = [];
	node.forEach((row) => rowsFromNode.push(rowShape(row.attrs.properties)));
	const rowsFromModel = prior.rows.map((_, r) => rowShape(prior.rowProperties?.[r]));
	return (
		JSON.stringify(fromNode) !== JSON.stringify(fromModel) ||
		JSON.stringify(gridOf(node) ?? null) !== JSON.stringify(prior.grid ?? null) ||
		JSON.stringify(rowsFromNode) !== JSON.stringify(rowsFromModel)
	);
}

/** The cell's own borders as the editor holds them; undefined when it has none. */
export function editedBorders(cell: ProseMirrorNode): TableCell['borders'] | undefined {
	const { directBorders } = cell.attrs;
	return typeof directBorders === 'string'
		? (JSON.parse(directBorders) as NonNullable<TableCell['borders']>)
		: undefined;
}

/**
 * Repeats the border sides edited on a merged cell in the cells it runs through: in the file each
 * row of a vertical merge has its own left and right border, and the last one has the bottom.
 */
export function carryMergeBorders(
	start: TableCell,
	before: TableCell['borders'],
	continuations: readonly TableCell[],
): void {
	const last = continuations.at(-1);
	for (const side of ['left', 'right', 'bottom'] as const) {
		const next = start.borders?.[side];
		if (!next || JSON.stringify(next) === JSON.stringify(before?.[side])) continue;
		for (const cell of continuations)
			if (side !== 'bottom' || cell === last)
				cell.borders = { ...cell.borders, [side]: structuredClone(next) };
	}
}

/**
 * Finds the cell of `rows` that a cell in the editor was, by its name: the first paragraph it had
 * when it was made. Paragraphs put before that one, or taken away, leave the others to know it by.
 */
export function sourceCells(rows: Table['rows']): (cell: ProseMirrorNode) => TableCell | undefined {
	const byFirst = new Map<string, TableCell>();
	const byAny = new Map<string, TableCell>();
	for (const cell of rows.flat()) {
		byFirst.set(keyOf(cell), cell);
		for (const { id } of cell.paragraphs) byAny.set(id, cell);
	}
	return (node) => {
		const key = cellKeyOf(node);
		const ids = node.children.flatMap(({ type, attrs }) =>
			type.name === 'paragraph' ? String(attrs.id) : [],
		);
		const named = byFirst.get(key);
		// A new cell of a split one is named by its own first paragraph: it has no source.
		if (named || key === ids[0]) return named;
		return byFirst.get(ids.find((id) => byFirst.has(id)) ?? '') ?? byAny.get(ids[0] ?? '');
	};
}

/** A table in a cell back to the model, from `prior`, the one it was, when the document had it. */
export type NestedConverter = (node: ProseMirrorNode, prior?: Table) => Table;

/** The tables in the cells of `table`, by id. */
export const tablesInCells = (table: Table | undefined): ReadonlyMap<string, Table> =>
	new Map(
		(table?.rows ?? [])
			.flat()
			.flatMap((cell) => cell.sourceBlocks ?? [])
			.flatMap((block) => (block.type === 'table' ? [[block.id, block]] : [])),
	);

/**
 * Puts the paragraphs and tables the editor's cell holds in `target`, in their order. A table of
 * `known` (`tablesInCells`) is built from what it was, any other one as a new table.
 */
export function setCellContent(
	target: TableCell,
	cell: ProseMirrorNode,
	convertParagraph: (paragraph: ProseMirrorNode) => Paragraph,
	convertNested: NestedConverter,
	known: ReadonlyMap<string, Table>,
): void {
	const blocks: Block[] = [];
	let preview = false;
	cell.forEach((child) => {
		if (child.type.name === 'paragraph') blocks.push(convertParagraph(child));
		else if (child.type.name === 'table') {
			const { id, copiedFrom } = child.attrs;
			blocks.push(convertNested(child, known.get(id) ?? known.get(copiedFrom)));
		} else preview = true;
	});
	const paragraphs = blocks.filter((block) => block.type === 'paragraph');
	if (paragraphs.length) target.paragraphs = paragraphs;
	// An older editor of the room shows a picture of the tables only: they stay as they were.
	if (preview) return;
	if (paragraphs.length < blocks.length) target.sourceBlocks = blocks;
	else {
		delete target.sourceBlocks;
		delete target.nestedTables;
	}
}

/**
 * Rebuilds `prior` from the edited `node`: rows, cells and merges as the node holds them, each
 * surviving cell cloned from its source cell by first-paragraph id.
 */
export function convertRestructuredTable(
	node: ProseMirrorNode,
	prior: Table,
	convertParagraph: (paragraph: ProseMirrorNode) => Paragraph,
	convertNested: NestedConverter,
	heldControl: (cell: ProseMirrorNode, prior: ContentControl | undefined) => Partial<TableCell>,
): Table {
	const updated = structuredClone(prior);
	updated.structureEditable = node.attrs.structureEditable === true;
	if (node.attrs.restructurable) updated.restructurable = true;
	else delete updated.restructurable;
	const sources = new Map<string, TableCell>();
	for (const row of prior.rows) for (const cell of row) sources.set(keyOf(cell), cell);
	const known = tablesInCells(prior);
	const before = tableGrid(prior);
	const merged = new Map<string, number>();
	for (const entry of before?.rows.flat() ?? [])
		if (entry.cell.verticalMerge === 'restart')
			merged.set(keyOf(entry.cell), rowSpanOf(before!, entry));
	const sourceOf = sourceCells(prior.rows);
	const slots = slotsOf(node);
	updated.rows = slots.map((row) =>
		row.map((slot): TableCell => {
			const base = slot.offset ? sources.get(slot.key) : sourceOf(slot.cell);
			const cell: TableCell = base ? structuredClone(base) : { paragraphs: [] };
			if (slot.span > 1) cell.gridSpan = slot.span;
			else delete cell.gridSpan;
			const width = slot.cell.attrs.widthTwips as TableCell['widthTwips'] | null;
			if (width != null) cell.widthTwips = width;
			else delete cell.widthTwips;
			// An older editor of the room does not say; an undone drag gives the share back.
			const { widthPercent } = slot.cell.attrs;
			if (!base || node.attrs.tablePropertiesKnown) delete cell.widthPercent;
			if (width == null && widthPercent > 0) cell.widthPercent = widthPercent;
			if (slot.offset > 0) {
				cell.verticalMerge = 'continue';
				if (!cell.paragraphs.length)
					cell.paragraphs = [{ type: 'paragraph', id: slot.key, runs: [{ text: '' }] }];
				return cell;
			}
			if (Number(slot.cell.attrs.rowspan) > 1) cell.verticalMerge = 'restart';
			// A merge start with nothing merged into it that the source already had stays as it was.
			else if (
				updated.structureEditable ||
				!(base?.verticalMerge === 'restart' && (merged.get(keyOf(base)) ?? 1) === 1)
			)
				delete cell.verticalMerge;
			setCellContent(cell, slot.cell, convertParagraph, convertNested, known);
			const attrs = slot.cell.attrs;
			if (!base || attrs.shadingEdited) {
				delete cell.shadingThemeFill;
				if (attrs.directShadingThemeFill)
					cell.shadingThemeFill = structuredClone(attrs.directShadingThemeFill);
				if (attrs.directShadingFill) cell.shadingFill = String(attrs.directShadingFill);
				else delete cell.shadingFill;
			}
			const borders = editedBorders(slot.cell);
			if (borders) cell.borders = borders;
			else if (!base) delete cell.borders;
			if (typeof attrs.margins === 'string')
				cell.margins = JSON.parse(attrs.margins) as NonNullable<TableCell['margins']>;
			if (typeof attrs.verticalAlign === 'string')
				cell.verticalAlign = attrs.verticalAlign as NonNullable<TableCell['verticalAlign']>;
			if (!base && attrs.textDirection) cell.textDirection = attrs.textDirection;
			delete cell.contentControl;
			Object.assign(cell, heldControl(slot.cell, base?.contentControl));
			return cell;
		}),
	);
	const continuations = new Map<ProseMirrorNode, TableCell[]>();
	const starts: { cell: TableCell; node: ProseMirrorNode }[] = [];
	slots.forEach((row, r) =>
		row.forEach((slot, index) => {
			const cell = updated.rows[r]?.[index];
			if (!cell) return;
			if (!slot.offset) starts.push({ cell, node: slot.cell });
			else continuations.set(slot.cell, [...(continuations.get(slot.cell) ?? []), cell]);
		}),
	);
	for (const start of starts)
		carryMergeBorders(
			start.cell,
			sourceOf(start.node)?.borders,
			continuations.get(start.node) ?? [],
		);
	const grid = gridOf(node);
	if (grid) updated.grid = grid as NonNullable<Table['grid']>;
	else if (node.attrs.tablePropertiesKnown) delete updated.grid;
	const properties: NonNullable<Table['rowProperties']> = [];
	node.forEach((row) => properties.push(structuredClone(row.attrs.properties ?? {})));
	if (properties.some((entry) => Object.keys(entry).length)) updated.rowProperties = properties;
	else delete updated.rowProperties;
	return updated;
}
