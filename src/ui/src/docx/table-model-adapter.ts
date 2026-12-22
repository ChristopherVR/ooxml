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
	ContentControl,
	DocumentModel,
	Paragraph,
	Table,
	TableCell,
	TableStyleCatalog,
} from 'ooxml-core/docx';
import { schema } from './schema';
import { parseBordersJson, tableCellViews, tableGrid, tableViewAttrs } from 'ooxml-core/docx/ui';
import {
	cellContent,
	convertRestructuredTable,
	structureChanged,
} from './table-restructure-convert';
import { gridOf, slotsOf } from './table-restructure';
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
	return typeof value === 'number' && Number.isFinite(value) && value >= 0 ? value : undefined;
}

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
				? cellSourceBlocks(cell).map((child) =>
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
					sourceCellKey: cellKey(cell),
					colspan: cell.gridSpan ?? 1,
					rowspan,
					continueKeys: continues.length ? JSON.stringify(continues.map(cellKey)) : null,
					widthTwips: attrs.widthTwips,
					widthPercent: cell.widthPercent ?? null,
					verticalAlign: attrs.verticalAlign,
					textDirection: cell.textDirection ?? null,
					shadingFill: attrs.shadingFill,
					directShadingFill: cell.shadingFill ?? null,
					borders: attrs.borders,
					directBorders: cell.borders ? JSON.stringify(cell.borders) : null,
					margins: attrs.margins,
					styleVerticalAlign: attrs.styleVerticalAlign,
					styleMargins: attrs.styleMargins,
					contentControl: cell.contentControl ?? null,
					// A merged-away cell's change shows on the cell it merged into.
					cellRevision:
						cell.cellRevision ?? continues.find((next) => next.cellRevision)?.cellRevision ?? null,
				},
				children,
			);
		});
		const heightTwips = block.rowProperties?.[rowIndex]?.heightTwips;
		return schema.node(
			'tableRow',
			{
				heightPx: heightTwips ? heightTwips / 15 : null,
				properties: block.rowProperties?.[rowIndex] ?? null,
			},
			cells,
		);
	});
	return schema.node(
		'table',
		{
			id: block.id,
			tablePropertiesKnown: true,
			tableStyleId: block.style ?? '',
			tableLook: block.look ?? null,
			tableLayout: block.layout ?? null,
			// Nested tables edit their text on the page; their grid and merges stay as authored.
			structureEditable: !nested && block.structureEditable !== false,
			restructurable:
				block.restructurable === true ||
				(nested && block.structureEditable !== false && Boolean(layout)),
			grid: block.grid ? JSON.stringify(block.grid) : null,
			layout: block.layout ?? null,
			...tableViewAttrs(block, tableStyles),
			inheritedCellMargins: JSON.stringify(
				resolveTableCellMargins(block.style ? { style: block.style } : {}, tableStyles),
			),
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
	const alignment = attrs.alignment;
	const indentTwips = attrs.indentTwips;

	return {
		// A change writes a physical alignment; otherwise keep the source's logical start/end.
		...((alignment === 'left' || alignment === 'center' || alignment === 'right') &&
			alignment !== prior?.alignment && { alignment, justification: alignment }),
		...(typeof indentTwips === 'number' &&
			Number.isSafeInteger(indentTwips) && {
				indentTwips: signedTwips(indentTwips),
			}),
		...(look && { look }),
		...(layout && { layout }),
		...(grid && { grid }),
		...(widthTwips != null && { widthTwips }),
		...(widthPercent != null && { widthPercent }),
		...(borders && { borders: borders as NonNullable<Table['borders']> }),
	};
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
	convertNested: (table: ProseMirrorNode) => Table,
	prior?: Table,
): Table['rows'] {
	let merged = false;
	node.forEach((row) =>
		row.forEach(({ attrs }) => {
			merged ||= Number(attrs.colspan) > 1 || Number(attrs.rowspan) > 1;
		}),
	);
	// The merged layout first, then what each cell holds: there is no source cell to take it from.
	if (merged && !prior) {
		const empty: Table = { type: 'table', id: '', rows: [] };
		const { rows } = convertRestructuredTable(
			node,
			empty,
			convertParagraph,
			() => empty,
			heldControl,
		);
		for (const [index, slots] of slotsOf(node).entries())
			for (const [at, { cell, offset }] of slots.entries())
				if (!offset)
					Object.assign(rows[index]![at]!, cellContent(cell, convertParagraph, convertNested), {
						...(cell.attrs.textDirection && { textDirection: cell.attrs.textDirection }),
					});
		return rows;
	}
	// Preserve untouched descriptors by source cell identity; direct border, shading and margin edits use
	// node attributes so editing text never flattens inherited table-style formatting.
	const priorCells = new Map<string, TableCell>();
	for (const row of prior?.rows ?? []) for (const cell of row) priorCells.set(cellKey(cell), cell);
	const legacy = !node.attrs.tablePropertiesKnown;
	const rows: Table['rows'] = [];
	node.forEach((row) => {
		const cells: Table['rows'][number] = [];
		row.forEach((cell) => {
			const content = cellContent(cell, convertParagraph, convertNested);
			const source = priorCells.get(String(cell.attrs.sourceCellKey || ''));
			const {
				paragraphs: _previous,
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
			cells.push({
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
				...content,
			});
			if (cell.attrs.shadingEdited) {
				const target = cells[cells.length - 1]!;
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
 * Patches paragraph content back into a merged/nested/complex table's prior structure by cell
 * identity, leaving row/cell layout, merges and descriptive properties exactly as they were.
 */
export function convertMergedTable(
	node: ProseMirrorNode,
	prior: Table,
	convertParagraph: (paragraph: ProseMirrorNode) => Paragraph,
): Table {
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
	node.forEach((row) =>
		row.forEach((cellNode) => {
			const target = cellByKey.get(String(cellNode.attrs.sourceCellKey || ''));
			if (!target) return;
			const paragraphs: Paragraph[] = [];
			const nested: ProseMirrorNode[] = [];
			cellNode.forEach((child) => {
				if (child.type.name === 'paragraph') paragraphs.push(convertParagraph(child));
				else if (child.type.name === 'table') nested.push(child);
			});
			if (paragraphs.length) target.paragraphs = paragraphs;
			const control = target.contentControl;
			delete target.contentControl;
			Object.assign(target, heldControl(cellNode, control));
			let index = 0;
			if (target.sourceBlocks)
				target.sourceBlocks = target.sourceBlocks.map((block) => {
					const node = block.type === 'table' ? nested[index++] : undefined;
					return node && block.type === 'table'
						? convertStructuredTable(node, block, convertParagraph)
						: block;
				});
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
): Table {
	if (
		(!node.attrs.restructurable && node.attrs.structureEditable === false) ||
		!structureChanged(node, prior)
	)
		return convertMergedTable(node, prior, convertParagraph);
	const updated = convertRestructuredTable(
		node,
		prior,
		convertParagraph,
		(inner, innerPrior) => convertStructuredTable(inner, innerPrior, convertParagraph),
		heldControl,
	);
	delete updated.contentControl;
	Object.assign(updated, tableControl(node, prior));
	return updated;
}
