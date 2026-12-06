// Resolves a table's "Formatted Table" change read from a file: its prior properties are in the
// document model, so the resolved table is patched back onto the table node.
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import {
	resolveTablePropertyRevisions,
	type Block,
	type DocumentModel,
	type Table,
} from 'ooxml-core/docx';
import { setTableRevisionResolver } from 'ooxml-core/docx/ui';
import { patchTableNode } from './table-tab-edits';

/** The table `id` among `blocks` and the tables nested in their cells. */
function findTable(blocks: readonly Block[], id: string): Table | undefined {
	for (const block of blocks) {
		if (block.type !== 'table') continue;
		if (block.id === id) return block;
		for (const row of block.rows)
			for (const cell of row) {
				const nested = findTable(cell.sourceBlocks ?? [], id);
				if (nested) return nested;
			}
	}
	return undefined;
}

/** Replaces the table `id` among `blocks` (and nested tables) with `table`. */
function replaceTable(blocks: readonly Block[], id: string, table: Table): Block[] {
	return blocks.map((block) => {
		if (block.type !== 'table') return block;
		if (block.id === id) return table;
		if (!block.rows.some((row) => row.some((cell) => cell.sourceBlocks?.length))) return block;
		return {
			...block,
			rows: block.rows.map((row) =>
				row.map((cell) =>
					cell.sourceBlocks
						? { ...cell, sourceBlocks: replaceTable(cell.sourceBlocks, id, table) }
						: cell,
				),
			),
		};
	});
}

/**
 * Lets `view` resolve table changes read from a file. The editor rebuilds some cell properties
 * (shading) from the host model, so the resolved table also replaces the model's before the
 * transaction is dispatched.
 */
export function registerTableRevisionResolver(
	view: EditorView,
	getModel: () => DocumentModel,
	setModel: (model: DocumentModel) => void,
): void {
	setTableRevisionResolver(view, (tr, pos, node: Node, mode, revision) => {
		const model = getModel();
		const id = String(node.attrs.id ?? '');
		const table = findTable(model.blocks, id);
		if (!table) return;
		const resolved = structuredClone(table);
		resolveTablePropertyRevisions(resolved, mode);
		setModel({ ...model, blocks: replaceTable(model.blocks, id, resolved) });
		// A change recorded here has its prior attributes put back by the editor.
		if (mode === 'reject' && !revision.prior)
			patchTableNode(tr, pos, node, resolved, model.tableStyles, model.theme);
	});
}
