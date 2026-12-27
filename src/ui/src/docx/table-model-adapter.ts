// Table <-> ProseMirror conversion. Merged/nested/complex tables (structureEditable === false)
// preserve their full source row/cell/descriptor structure and only patch paragraph content by
// id, because vertical-merge continuation cells and nested-table previews have no 1:1 visible
// ProseMirror node to rebuild from; simple tables keep the existing rebuild-from-doc path.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	cellSourceBlocks,
	removedByEdit,
	resolveTableCellMargins,
	signedTwips,
	twips,
} from 'ooxml-core/docx';
import type {
	Block,
	ContentControl,
	DocumentModel,
	Paragraph,
	Table,
	TableCell,
	TableStyleCatalog,
} from 'ooxml-core/docx';
import { schema } from './schema';
import {
	parseBordersJson,
	tableCellViews,
	tableGrid,
	tableViewAttrs,
	writtenCellSpacing,
	type TableCellView,
} from 'ooxml-core/docx/ui';
import {
	carryMergeBorders,
	convertRestructuredTable,
	editedBorders,
	setCellContent,
	sourceCells,
	structureChanged,
	tablesInCells,
	type NestedConverter,
} from './table-restructure-convert';
import { gridOf, keysOf } from './table-restructure';
import { tableRevisionAttribute } from './table-revision-model';

function cellKey(cell: TableCell): string {
	return cell.paragraphs[0]?.id ?? '';
}

function readWidthTwips(value: unknown): TableCell['widthTwips'] {
	return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0
		? twips(value)
		: undefined;
}

function readWidthPercent(value: unknown): number | undefined {
	return typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : undefined;
}

/** What a table node holds of the table's own formatting, and of its style to show it. */
export function tableFormatAttrs(
	block: Table,
	tableStyles?: TableStyleCatalog,
	theme?: DocumentModel['theme'],
) {
	return {
		tablePropertiesKnown: true,
		tableStyleId: block.style ?? '',
		tableLook: block.look ?? null,
		tableLayout: block.layout ?? null,
		grid: block.grid ? JSON.stringify(block.grid) : null,
		layout: block.layout ?? null,
		...tableViewAttrs(block, tableStyles, theme),
		inheritedCellMargins: JSON.stringify(
			resolveTableCellMargins(block.style ? { style: block.style } : {}, tableStyles),
		),
	};
}

export const rowFormatAttrs = (
	properties: NonNullable<Table['rowProperties']>[number] | undefined,
): { heightPx: number | null; properties: object | null } => ({
	heightPx: properties?.heightTwips ? properties.heightTwips / 15 : null,
	properties: properties ?? null,
});

/** What a cell node holds of the cell's own formatting beside what it shows (`attrs`). */
export const cellFormatAttrs = (cell: TableCell, attrs: TableCellView['attrs']) => ({
	widthTwips: attrs.widthTwips,
	widthPercent: cell.widthPercent ?? null,
	verticalAlign: attrs.verticalAlign,
	textDirection: cell.textDirection ?? null,
	shadingFill: attrs.shadingFill,
	// A theme colour or pattern of its own as it shows, for a copy of the cell.
	directShadingFill:
		(cell.shadingThemeFill || cell.percentageShading ? attrs.shadingFill : cell.shadingFill) ??
		null,
	borders: attrs.borders,
	directBorders: cell.borders ? JSON.stringify(cell.borders) : null,
	margins: attrs.margins,
	mirrored: attrs.mirrored,
	styleVerticalAlign: attrs.styleVerticalAlign,
	styleMargins: attrs.styleMargins,
});

/** A table without a row shows nothing, and the editor has no node for it. */
export const withoutRowlessTables = (blocks: readonly Block[]) =>
	blocks.filter((block) => block.type === 'paragraph' || block.rows.length > 0);

export function tableNode(
	block: Table,
	paragraphNode: (paragraph: Paragraph) => ProseMirrorNode,
	tableStyles?: TableStyleCatalog,
	theme?: DocumentModel['theme'],
	nested = false,
): ProseMirrorNode {
	const layout = tableGrid(block);
	const rows = tableCellViews(block, tableStyles, theme).map((views, rowIndex) => {
		const cells = views.map(({ cell, rowspan, continues, attrs }) => {
			const children = cell.sourceBlocks
				? withoutRowlessTables(cellSourceBlocks(cell)).map((child) =>
						child.type === 'paragraph'
							? paragraphNode(child)
							: tableNode(child, paragraphNode, tableStyles, theme, true),
					)
				: [
						...cell.paragraphs.map(paragraphNode),
						...(cell.nestedTables ?? []).map((preview) =>
							schema.nodes.nestedTablePreview.create({ rowsJson: JSON.stringify(preview.rows) }),
						),
					];
			return schema.node(
				'tableCell',
				{
					...cellFormatAttrs(cell, attrs),
					sourceCellKey: cellKey(cell),
					colspan: cell.gridSpan ?? 1,
					rowspan,
					continueKeys: continues.length ? JSON.stringify(continues.map(cellKey)) : null,
					contentControl: cell.contentControl ?? null,
					// A merged-away cell's change shows on the cell it merged into.
					cellRevision:
						cell.cellRevision ?? continues.find((next) => next.cellRevision)?.cellRevision ?? null,
				},
				children,
			);
		});
		return schema.node('tableRow', rowFormatAttrs(block.rowProperties?.[rowIndex]), cells);
	});
	return schema.node(
		'table',
		{
			...tableFormatAttrs(block, tableStyles, theme),
			id: block.id,
			// Nested tables edit their text on the page; their grid and merges stay as authored.
			structureEditable: !nested && block.structureEditable !== false,
			restructurable:
				block.restructurable === true ||
				(nested && block.structureEditable !== false && Boolean(layout)),
			contentControl: block.contentControl ?? null,
			outerContentControls: block.outerContentControls ?? null,
			propertyRevision: tableRevisionAttribute(block),
		},
		rows,
	);
}

/** Older collaboration nodes omitted table properties. Current nodes can intentionally clear them. */
export function tablePropertiesFromNode(node: ProseMirrorNode, prior?: Table): Partial<Table> {
	const { attrs } = node;
	const fallback = attrs.tablePropertiesKnown ? undefined : prior;
	const look = attrs.tableLook ?? fallback?.look;
	const layout =
		attrs.tableLayout === 'fixed' || attrs.tableLayout === 'autofit'
			? attrs.tableLayout
			: fallback?.layout;
	const grid = gridOf(node)?.map(twips) ?? fallback?.grid;
	const widthTwips = readWidthTwips(attrs.widthTwips) ?? fallback?.widthTwips;
	const widthPercent = readWidthPercent(attrs.widthPercent) ?? fallback?.widthPercent;
	const borders = parseBordersJson(attrs.borders) ?? fallback?.borders;
	// Cleared on the node (an undone drag of the table's edge) means that the table has none.
	const alignment = attrs.alignment ?? fallback?.alignment;
	const indentTwips = attrs.indentTwips ?? fallback?.indentTwips;
	const rightToLeft = attrs.rightToLeft ?? prior?.rightToLeft;

	return {
		// A change writes left or right; otherwise keep the source's start or end.
		...((alignment === 'left' || alignment === 'center' || alignment === 'right') && {
			alignment,
			...(alignment !== prior?.alignment
				? { justification: alignment }
				: prior?.justification && { justification: prior.justification }),
		}),
		...(typeof indentTwips === 'number' &&
			Number.isSafeInteger(indentTwips) && {
				indentTwips: signedTwips(indentTwips),
			}),
		...(rightToLeft && { rightToLeft: true }),
		...(look && { look }),
		...(layout && { layout }),
		...(grid && { grid }),
		...(widthTwips != null && { widthTwips }),
		...(widthPercent != null && { widthPercent }),
		...(borders && { borders: borders as NonNullable<Table['borders']> }),
		...cellSpacingFromNode(node, prior),
	};
}

/** The written properties of a table whose cell spacing the editor changed. */
function cellSpacingFromNode(
	node: ProseMirrorNode,
	prior: Table | undefined,
): Pick<Table, 'writtenProperties'> {
	const written = writtenCellSpacing(prior?.writtenProperties, node.attrs.cellSpacing);
	return written === prior?.writtenProperties
		? {}
		: ({ writtenProperties: written } as Pick<Table, 'writtenProperties'>);
}

/**
 * The control around a table or a cell as the editor holds it (picked values, cleared
 * placeholders): a temporary one is gone after an edit. The editor takes no other control off a
 * table or a cell, so one the node lacks (a document shared with an editor that kept none there)
 * stays as `prior` had it, and its `w:sdt` is never unwrapped.
 */
function heldControl(
	node: ProseMirrorNode,
	prior: ContentControl | undefined,
): { contentControl?: ContentControl } {
	const control = (node.attrs.contentControl as ContentControl | null) ?? prior;
	return control && (node.attrs.contentControl || !removedByEdit(control))
		? { contentControl: structuredClone(control) }
		: {};
}

/** The block control around a table as the editor holds it. */
export function tableControl(
	node: ProseMirrorNode,
	prior?: Table,
): Pick<Table, 'contentControl' | 'outerContentControls'> {
	const own = heldControl(node, prior?.contentControl);
	// An older editor of the room holds only the table's own control: the rest stay as they were.
	const outer: ContentControl[] | undefined =
		node.attrs.outerContentControls ?? prior?.outerContentControls;
	return { ...own, ...(outer && { outerContentControls: structuredClone(outer) }) };
}

/** Reads editable formatting from nodes rather than a stale prior model. */
export function tableFormattingFromNode(node: ProseMirrorNode): {
	rowProperties: Table['rowProperties'];
	cellMargins: Table['cellMargins'];
} {
	const rowProperties: NonNullable<Table['rowProperties']> = [];
	node.forEach((row) => rowProperties.push(structuredClone(row.attrs.properties ?? {})));
	return {
		rowProperties: rowProperties.some((row) => Object.keys(row).length) ? rowProperties : undefined,
		cellMargins:
			typeof node.attrs.cellMargins === 'string'
				? (JSON.parse(node.attrs.cellMargins) as Table['cellMargins'])
				: undefined,
	};
}

/**
 * Rebuilds a simple (structurally editable) table directly from its visible ProseMirror rows. One
 * the document did not have when it was loaded (a building block's) can have merged cells too.
 */
export function convertSimpleTable(
	node: ProseMirrorNode,
	convertParagraph: (paragraph: ProseMirrorNode) => Paragraph,
	convertNested: NestedConverter,
	prior?: Table,
): Table['rows'] {
	let merged = false;
	node.forEach((row) =>
		row.forEach(({ attrs }) => {
			merged ||= Number(attrs.colspan) > 1 || Number(attrs.rowspan) > 1;
		}),
	);
	if (merged && !prior) {
		const empty: Table = { type: 'table', id: '', rows: [] };
		return convertRestructuredTable(node, empty, convertParagraph, convertNested, heldControl).rows;
	}
	// Preserve untouched descriptors by source cell identity; direct border, shading and margin edits use
	// node attributes so editing text never flattens inherited table-style formatting.
	const sourceOf = sourceCells(prior?.rows ?? []);
	const known = tablesInCells(prior);
	const legacy = !node.attrs.tablePropertiesKnown;
	const rows: Table['rows'] = [];
	node.forEach((row) => {
		const cells: Table['rows'][number] = [];
		row.forEach((cell) => {
			const source = sourceOf(cell);
			const {
				borders: _borders,
				margins: _margins,
				verticalAlign: _verticalAlign,
				textDirection: _textDirection,
				widthTwips: _widthTwips,
				widthPercent: _widthPercent,
				contentControl: _control,
				...properties
			} = source ?? { paragraphs: [] };
			const direct = typeof cell.attrs.directBorders === 'string' ? cell.attrs.directBorders : null;
			const widthTwips = readWidthTwips(cell.attrs.widthTwips);
			const widthPercent =
				readWidthPercent(cell.attrs.widthPercent) ?? (legacy ? source?.widthPercent : undefined);
			const target: TableCell = {
				...structuredClone(properties),
				...(widthTwips !== undefined && { widthTwips }),
				...(widthPercent !== undefined && { widthPercent }),
				...(direct ? { borders: JSON.parse(direct) as NonNullable<TableCell['borders']> } : {}),
				...(/^(lrTb|tbRl|btLr|tb|rl|lr|tbV|rlV|lrV|lrTbV|tbLrV|tbRlV)$/.test(
					String(cell.attrs.textDirection),
				)
					? { textDirection: cell.attrs.textDirection }
					: {}),
				...(typeof cell.attrs.verticalAlign === 'string'
					? { verticalAlign: cell.attrs.verticalAlign as NonNullable<TableCell['verticalAlign']> }
					: {}),
				...(typeof cell.attrs.margins === 'string'
					? { margins: JSON.parse(cell.attrs.margins) as NonNullable<TableCell['margins']> }
					: {}),
				...heldControl(cell, source?.contentControl),
			};
			setCellContent(target, cell, convertParagraph, convertNested, known);
			cells.push(target);
			// A cell that an undo brought back has no source: what the editor holds is all there is.
			if (cell.attrs.shadingEdited || (!source && cell.attrs.directShadingFill)) {
				delete target.shadingThemeFill;
				delete target.percentageShading;
				target.shadingFill = String(cell.attrs.directShadingFill);
				if (cell.attrs.directShadingThemeFill)
					target.shadingThemeFill = structuredClone(cell.attrs.directShadingThemeFill);
			}
		});
		rows.push(cells);
	});
	return rows;
}

/**
 * Patches paragraph content and cell borders back into a merged/nested/complex table's prior structure by cell
 * identity, leaving row/cell layout, merges and descriptive properties exactly as they were.
 */
export function convertMergedTable(
	node: ProseMirrorNode,
	prior: Table,
	convertParagraph: (paragraph: ProseMirrorNode) => Paragraph,
	convertNested: NestedConverter,
): Table {
	const known = tablesInCells(prior);
	const updated = structuredClone(prior);
	delete updated.contentControl;
	Object.assign(updated, tableControl(node, prior));
	const cellByKey = new Map<string, TableCell>();
	for (const row of updated.rows) for (const cell of row) cellByKey.set(cellKey(cell), cell);
	// A row's control as the editor holds it (a temporary one goes after an edit); the rows of a
	// merged table stay as they were, one node per row.
	node.forEach((row, _offset, index) => {
		const properties = updated.rowProperties?.[index];
		if (!properties) return;
		delete properties.contentControl;
		const own = row.attrs.properties as NonNullable<Table['rowProperties']>[number] | null;
		const control = own?.contentControl;
		if (control) properties.contentControl = structuredClone(control);
	});
	const targetOf = sourceCells(updated.rows);
	const targets = new Map(
		node.children.flatMap((row) => row.children.map((cell) => [cell, targetOf(cell)] as const)),
	);
	node.forEach((row) =>
		row.forEach((cellNode) => {
			const target = targets.get(cellNode);
			if (!target) return;
			setCellContent(target, cellNode, convertParagraph, convertNested, known);
			const borders = editedBorders(cellNode);
			if (borders && JSON.stringify(borders) !== JSON.stringify(target.borders)) {
				const before = target.borders;
				target.borders = borders;
				carryMergeBorders(
					target,
					before,
					keysOf(cellNode).flatMap((key) => cellByKey.get(key) ?? []),
				);
			}
			const control = target.contentControl;
			delete target.contentControl;
			Object.assign(target, heldControl(cellNode, control));
		}),
	);
	return updated;
}

/**
 * A merged or nested table back to the model: rebuilt from the node when its cells, merges or
 * grid were edited, otherwise patched by cell identity so its structure stays as authored.
 */
export function convertStructuredTable(
	node: ProseMirrorNode,
	prior: Table,
	convertParagraph: (paragraph: ProseMirrorNode) => Paragraph,
	convertNested: NestedConverter,
): Table {
	if (
		(!node.attrs.restructurable && node.attrs.structureEditable === false) ||
		!(structureChanged(node, prior) || placementChanged(node, prior))
	)
		return convertMergedTable(node, prior, convertParagraph, convertNested);
	const updated = convertRestructuredTable(
		node,
		prior,
		convertParagraph,
		convertNested,
		heldControl,
	);
	delete updated.contentControl;
	Object.assign(updated, tableControl(node, prior), cellSpacingFromNode(node, prior));
	return withPlacement(updated, node);
}

/** Whether the node gives the table another width or indent than the model does. */
const placementChanged = ({ attrs }: ProseMirrorNode, prior: Table): boolean =>
	Boolean(attrs.tablePropertiesKnown) &&
	PLACEMENT.some((key) => (attrs[key] ?? null) !== (prior[key] ?? null));

const PLACEMENT = ['widthTwips', 'widthPercent', 'indentTwips'] as const;

/** The width and indent a drag of the table's borders gave it. */
function withPlacement(table: Table, node: ProseMirrorNode): Table {
	if (!placementChanged(node, table)) return table;
	const { widthTwips: _width, widthPercent: _percent, indentTwips: _indent, ...rest } = table;
	const { widthTwips, widthPercent, indentTwips } = tablePropertiesFromNode(node, table);
	return {
		...rest,
		...(widthTwips !== undefined && { widthTwips }),
		...(widthPercent !== undefined && { widthPercent }),
		...(indentTwips !== undefined && { indentTwips }),
	};
}
