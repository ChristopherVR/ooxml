import type { EditorState, Transaction } from 'prosemirror-state';
import { createIdGenerator } from '../../collab/identity';
import { mapStoryBlocks } from '../cell-blocks';
import type { DocumentModel } from '../model';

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

/** The new id of each of `ids`, in document order, that an earlier one has already. */
function idsOfTheirOwn(ids: readonly string[]): (string | undefined)[] {
	const reserved = new Set(ids);
	const seen = new Set<string>();
	return ids.map((id) => {
		if (!id || !seen.has(id)) {
			seen.add(id);
			return undefined;
		}
		let copy = 2;
		while (reserved.has(`${id}-${copy}`)) copy++;
		reserved.add(`${id}-${copy}`);
		return `${id}-${copy}`;
	});
}

/**
 * New ids for blocks that others' changes left with the id of an earlier block: two people who
 * moved the same text while apart each brought a copy. The id depends on the document alone, so
 * every editor that sees the two gives the second one the same id.
 */
export function separateDuplicateIds(state: EditorState): Transaction | null {
	const places: number[] = [];
	const ids: string[] = [];
	state.doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph' && node.type.name !== 'table') return;
		places.push(pos);
		ids.push(String(node.attrs.id || ''));
	});
	const transaction = state.tr.setMeta('addToHistory', false);
	for (const [index, id] of idsOfTheirOwn(ids).entries())
		if (id !== undefined) transaction.setNodeAttribute(places[index]!, 'id', id);
	return transaction.docChanged ? transaction : null;
}

/**
 * `model` with those ids in its body, for the copy that an editor saves: when only viewers are in
 * the room, nobody writes them to the shared document.
 */
export function withSeparateIds(model: DocumentModel): DocumentModel {
	const ids: string[] = [];
	const note = (id: string) => {
		ids.push(id);
		return id;
	};
	mapStoryBlocks(
		model.blocks,
		(paragraph) => {
			note(paragraph.id);
			return paragraph;
		},
		note,
	);
	const own = idsOfTheirOwn(ids);
	if (own.every((id) => id === undefined)) return model;
	let at = 0;
	return {
		...model,
		blocks: mapStoryBlocks(
			model.blocks,
			(paragraph) => {
				const id = own[at++];
				return id === undefined ? paragraph : { ...paragraph, id };
			},
			(id) => own[at++] ?? id,
		),
	};
}
