import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { DocumentModel, Table } from '../model';
import { resolveTablePropertyRevisions, tablePropertyRevisions } from '../property-revisions';

/** Writes a resolved table's properties onto its editor node (the host's table patcher). */
export type TableNodePatcher = (tr: Transaction, pos: number, node: Node, table: Table) => void;

/**
 * Accepts or rejects the tracked property changes ("Formatted Table") of every top-level table
 * of the editor document, as Word's Accept All and Reject All do. The editor holds a table's
 * row properties on its nodes and the rest in the host model, so `patch` writes the resolved
 * properties onto the nodes and the returned model (undefined when no table had a change) is
 * the host model to keep before `tr` is dispatched.
 */
export function resolveTablePropertyChanges(
	tr: Transaction,
	model: DocumentModel,
	mode: 'accept' | 'reject',
	patch: TableNodePatcher,
): DocumentModel | undefined {
	const tables = new Map(
		model.blocks.flatMap((block) => (block.type === 'table' ? [[block.id, block] as const] : [])),
	);
	const resolved = new Map<string, Table>();
	tr.doc.forEach((node, pos) => {
		if (node.type.name !== 'table') return;
		const table = tables.get(String(node.attrs.id ?? ''));
		if (!table) return;
		// The editor's row properties are current; the model's may predate the last edit.
		const current = structuredClone(table);
		if (node.childCount === current.rows.length) {
			const rows: NonNullable<Table['rowProperties']> = [];
			node.forEach((row) => rows.push(structuredClone(row.attrs.properties ?? {})));
			current.rowProperties = rows;
		}
		if (!tablePropertyRevisions(current).length) return;
		resolveTablePropertyRevisions(current, mode);
		resolved.set(table.id, current);
		patch(tr, pos, node, current);
	});
	if (!resolved.size) return undefined;
	return {
		...model,
		blocks: model.blocks.map((block) =>
			block.type === 'table' ? (resolved.get(block.id) ?? block) : block,
		),
	};
}

/** Whether a top-level table of `model` has a tracked property change to accept or reject. */
export const hasTablePropertyChanges = (model: DocumentModel): boolean =>
	model.blocks.some((block) => block.type === 'table' && tablePropertyRevisions(block).length > 0);
