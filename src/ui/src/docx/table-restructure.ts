// A merged or nested table in the editor holds one node per visible cell (a vertical merge is one
// node with a rowspan); the cells it continues through are only named, in `continueKeys`. This
// module lays such a node out on its grid and converts it to and from the core table model, so
// the core structure edits (ooxml-core/docx table-structure) run on it and their result comes
// back as editor nodes that keep the content of every surviving cell.
import type { Table, TableCell } from 'ooxml-core/docx';
import {
	rowSpanOf,
	continuationsOf,
	slotsOf,
	tableGrid,
	writtenCellSpacing,
} from 'ooxml-core/docx/ui';
import { Fragment, type Node as ProseMirrorNode } from 'prosemirror-model';
import { schema } from './schema';

export { cellKeyOf, keysOf, slotsOf, type Slot } from 'ooxml-core/docx/ui';

export const gridOf = (table: ProseMirrorNode): number[] | undefined => {
	try {
		const parsed: unknown = table.attrs.grid ? JSON.parse(String(table.attrs.grid)) : undefined;
		if (!Array.isArray(parsed)) return;
		const widths = parsed.map(Number);
		return widths.every((width) => Number.isSafeInteger(width) && width >= 0) ? widths : undefined;
	} catch {
		return undefined;
	}
};

/** Without the rows that have no cell: two people took out the columns that the other left. */
export function withoutEmptyRows(table: ProseMirrorNode): ProseMirrorNode {
	if (table.children.every((row) => row.childCount)) return table;
	const slots = slotsOf(table);
	return table.copy(Fragment.from(table.children.filter((_, row) => slots[row]!.length)));
}

const json = <T>(value: unknown): T | undefined => {
	try {
		return typeof value === 'string' ? (JSON.parse(value) as T) : undefined;
	} catch {
		return undefined;
	}
};

/** The core model of a table node: cell ids, spans, merges, widths and the formatting new cells copy. */
export function skeletonOf(table: ProseMirrorNode): Table {
	const rows = slotsOf(table).map((slots) =>
		slots.map((slot): TableCell => {
			const { cell } = slot;
			const base: TableCell =
				slot.offset === 0
					? { paragraphs: [] }
					: { paragraphs: [{ type: 'paragraph', id: slot.key, runs: [{ text: '' }] }] };
			if (slot.span > 1) base.gridSpan = slot.span;
			const width = cell.attrs.widthTwips as TableCell['widthTwips'] | null;
			if (width != null) base.widthTwips = width;
			if (slot.offset > 0) {
				base.verticalMerge = 'continue';
				return base;
			}
			if (Number(cell.attrs.rowspan) > 1) base.verticalMerge = 'restart';
			cell.forEach((child) => {
				if (child.type.name === 'paragraph') {
					// Inline atoms can have no text. Mark their paragraph as occupied in the skeleton.
					const text = child.textContent || (child.childCount ? '\uFFFC' : '');
					base.paragraphs.push({
						type: 'paragraph',
						id: String(child.attrs.id),
						runs: [{ text }],
					});
				} else if (child.type.name === 'table')
					(base.sourceBlocks ??= []).push({ type: 'table', id: String(child.attrs.id), rows: [] });
				else (base.nestedTables ??= []).push({ rows: [] });
			});
			if (!base.paragraphs.length)
				base.paragraphs.push({ type: 'paragraph', id: slot.key, runs: [{ text: '' }] });
			if (cell.attrs.verticalAlign) base.verticalAlign = cell.attrs.verticalAlign;
			if (cell.attrs.directShadingFill) base.shadingFill = String(cell.attrs.directShadingFill);
			if (cell.attrs.directShadingThemeFill)
				base.shadingThemeFill = cell.attrs.directShadingThemeFill;
			if (cell.attrs.textDirection) base.textDirection = cell.attrs.textDirection;
			const borders = json<NonNullable<TableCell['borders']>>(cell.attrs.directBorders);
			if (borders) base.borders = borders;
			const margins = json<NonNullable<TableCell['margins']>>(cell.attrs.margins);
			if (margins) base.margins = margins;
			return base;
		}),
	);
	const model: Table = { type: 'table', id: String(table.attrs.id), rows };
	const grid = gridOf(table);
	if (grid) model.grid = grid as NonNullable<Table['grid']>;
	const written = writtenCellSpacing(undefined, table.attrs.cellSpacing);
	if (written) model.writtenProperties = written;
	const properties: NonNullable<Table['rowProperties']> = [];
	table.forEach((row) => properties.push(structuredClone(row.attrs.properties ?? {})));
	if (properties.some((entry) => Object.keys(entry).length)) model.rowProperties = properties;
	return model;
}

const FORMAT_KEYS = [
	'style',
	'align',
	'justification',
	'direction',
	'spacingBeforeTwips',
	'spacingAfterTwips',
	'lineSpacingTwips',
	'lineSpacingRule',
	'indentLeftTwips',
	'indentRightTwips',
	'indentStartTwips',
	'indentEndTwips',
	'firstLineTwips',
	'hangingTwips',
] as const;

function paragraphNode(
	model: Table['rows'][number][number]['paragraphs'][number],
	known: Map<string, ProseMirrorNode>,
): ProseMirrorNode {
	const existing = known.get(model.id);
	if (existing) return existing;
	const attrs: Record<string, unknown> = { id: model.id };
	const source = model as unknown as Record<string, unknown>;
	for (const key of FORMAT_KEYS) if (source[key] !== undefined) attrs[key] = source[key];
	return schema.nodes.paragraph.create(attrs);
}

/**
 * The width of a table whose columns came or went: it keeps its share of them, as in Word. An
 * automatic width stays one.
 */
export function widthForGrid(table: ProseMirrorNode, grid: readonly number[] | undefined) {
	const total = (widths: readonly number[] = []) => widths.reduce((sum, width) => sum + width, 0);
	const { widthTwips, widthPercent } = table.attrs;
	const ratio = total(grid) / total(gridOf(table));
	if (!Number.isFinite(ratio) || ratio <= 0) return {};
	return {
		...(Number(widthTwips) > 0 && { widthTwips: Math.round(Number(widthTwips) * ratio) }),
		// A share of the text width, in the steps of the file; new columns take it to all of it at most.
		...(Number(widthPercent) > 0 && {
			widthPercent:
				Math.round(
					Math.min(Number(widthPercent) * ratio, Math.max(1, Number(widthPercent))) * 5000,
				) / 5000,
		}),
	};
}

/** A table node for `result`, a structure edit of `old`'s skeleton; surviving cells keep their content. */
export function nodeFromResult(
	old: ProseMirrorNode,
	result: Table,
	nested: boolean,
): ProseMirrorNode | undefined {
	const grid = tableGrid(result);
	if (!grid) return undefined;
	const cellOf = new Map<string, ProseMirrorNode>();
	const known = new Map<string, ProseMirrorNode>();
	for (const row of slotsOf(old))
		for (const slot of row) {
			if (slot.offset) continue;
			slot.cell.forEach((child) => {
				if (child.type.name !== 'paragraph') return;
				known.set(String(child.attrs.id), child);
				cellOf.set(String(child.attrs.id), slot.cell);
			});
		}
	const rows = grid.rows.map((entries, r) => {
		const cells: ProseMirrorNode[] = [];
		for (const entry of entries) {
			const model = entry.cell;
			if (model.verticalMerge === 'continue') continue;
			const rowspan = rowSpanOf(grid, entry);
			const keys = continuationsOf(grid, entry).map((c) => c.cell.paragraphs[0]?.id ?? '');
			const ids = model.paragraphs.map((p) => p.id);
			const source = ids.map((id) => cellOf.get(id)).find(Boolean);
			const lead = source?.children.find((child) => child.type.name === 'paragraph');
			const attrs: Record<string, unknown> = {
				...(source?.attrs ?? {}),
				sourceCellKey: ids.includes(String(lead?.attrs.id))
					? source?.attrs.sourceCellKey || ids[0] || ''
					: ids[0] || '',
				colspan: entry.span,
				rowspan,
				widthTwips: model.widthTwips ?? null,
				...(model.widthTwips !== undefined && { widthPercent: null }),
				continueKeys: keys.length ? JSON.stringify(keys) : null,
			};
			if (!source) {
				Object.assign(attrs, {
					verticalAlign: model.verticalAlign ?? null,
					shadingFill: model.shadingFill ?? null,
					directShadingFill: model.shadingFill ?? null,
					directShadingThemeFill: model.shadingThemeFill ?? null,
					textDirection: model.textDirection ?? null,
					borders: model.borders ? JSON.stringify(model.borders) : null,
					directBorders: model.borders ? JSON.stringify(model.borders) : null,
					margins: model.margins ? JSON.stringify(model.margins) : null,
					mirrored: Boolean(old.attrs.rightToLeft),
					contentControl: null,
				});
			}
			const content: ProseMirrorNode[] = [];
			const wanted = new Set(ids);
			// A split deals the paragraphs out over several cells. What else the source holds (a nested
			// table) goes with its first paragraph, into one of them.
			const first = lead !== undefined && wanted.has(String(lead.attrs.id));
			source?.forEach((child) => {
				if (child.type.name === 'paragraph' ? wanted.has(String(child.attrs.id)) : first)
					content.push(child);
			});
			const present = new Set(content.map((child) => String(child.attrs.id)));
			for (const paragraph of model.paragraphs)
				if (!present.has(paragraph.id)) content.push(paragraphNode(paragraph, known));
			cells.push(schema.nodes.tableCell.create(attrs, content));
		}
		const properties = result.rowProperties?.[r];
		const height = properties?.heightTwips;
		return schema.nodes.tableRow.create(
			{
				heightPx: height ? height / 15 : null,
				properties: properties && Object.keys(properties).length ? properties : null,
			},
			cells,
		);
	});
	return schema.nodes.table.create(
		{
			...old.attrs,
			structureEditable:
				!nested &&
				rows.every((row) => row.childCount === (result.grid?.length ?? row.childCount)) &&
				rows.every((row) =>
					row.children.every(
						(cell) =>
							cell.attrs.colspan === 1 &&
							cell.attrs.rowspan === 1 &&
							cell.children.every((block) => block.type === schema.nodes.paragraph),
					),
				),
			restructurable: true,
			grid: result.grid ? JSON.stringify(result.grid) : null,
			...widthForGrid(old, result.grid),
		},
		rows,
	);
}
