import type { EditorState, Transaction } from 'prosemirror-state';
import { createIdGenerator } from '../../collab/identity';

/** Generates collision-resistant document IDs within one unique client session. */
export function createCollaborationIdGenerator(clientId: string): (kind: string) => string {
	// The `dve` prefix keeps ids wire-compatible with documents written before the shared area.
	return createIdGenerator(clientId, 'dve');
}

/** Repairs missing or duplicate block IDs on local transactions. */
export function repairCollaborativeDocumentIds(
	state: EditorState,
	clientId: string,
	idGenerator = createCollaborationIdGenerator(clientId),
): Transaction | null {
	const reserved = new Set<string>();
	const seen = new Set<string>();
	state.doc.descendants((node) => {
		if ((node.type.name === 'paragraph' || node.type.name === 'table') && node.attrs.id)
			reserved.add(String(node.attrs.id));
	});
	let transaction = state.tr;
	state.doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph' && node.type.name !== 'table') return;
		const id = String(node.attrs.id || '');
		if (id && !seen.has(id)) {
			seen.add(id);
			return;
		}
		let generated = '';
		const kind = node.type.name === 'table' ? 'table' : 'paragraph';
		do generated = idGenerator(kind);
		while (reserved.has(generated));
		reserved.add(generated);
		seen.add(generated);
		transaction = transaction.setNodeMarkup(pos, undefined, { ...node.attrs, id: generated });
	});
	return transaction.docChanged ? transaction : null;
}

/** @deprecated Use repairCollaborativeDocumentIds to include table IDs as well. */
export const repairCollaborativeParagraphIds = repairCollaborativeDocumentIds;

/**
 * New ids for blocks that others' changes left with the id of an earlier block: two people who
 * moved the same text while apart each brought a copy. The id depends on the document alone, so
 * every editor that sees the two gives the second one the same id.
 */
export function separateDuplicateIds(state: EditorState): Transaction | null {
	const reserved = new Set<string>();
	const duplicates: { pos: number; id: string }[] = [];
	state.doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph' && node.type.name !== 'table') return;
		const id = String(node.attrs.id || '');
		if (id && reserved.has(id)) duplicates.push({ pos, id });
		else if (id) reserved.add(id);
	});
	if (!duplicates.length) return null;
	const transaction = state.tr.setMeta('addToHistory', false);
	for (const { pos, id } of duplicates) {
		let copy = 2;
		while (reserved.has(`${id}-${copy}`)) copy++;
		reserved.add(`${id}-${copy}`);
		transaction.setNodeAttribute(pos, 'id', `${id}-${copy}`);
	}
	return transaction;
}
