import type { Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { Mapping, type StepMap } from 'prosemirror-transform';
import { createIdGenerator } from '../../collab/identity';
import { mapStoryBlocks } from '../cell-blocks';
import { isCommentPoint } from '../comment-points';
import type { DocumentModel, Paragraph, TextRun } from '../model';
import {
	anchorBasis,
	anchorsCurrent,
	anchorStartNames,
	storedAnchors,
	type TextAnchor,
} from '../text-anchors';
import { commentIdsFromNode } from './comment-anchors';
import { withoutCommentAnchors } from './comment-commands';
import { CONTROL_EDIT_META } from './content-control-commands';
import { sectionEndsAfter } from './section-ends';
import { MOVED_BLOCKS_META } from './shared-document';
import { UNRECORDED_META } from './track-changes-mode';

/** Generates collision-resistant document IDs within one unique client session. */
export function createCollaborationIdGenerator(clientId: string): (kind: string) => string {
	// The `dve` prefix keeps ids wire-compatible with documents written before the shared area.
	return createIdGenerator(clientId, 'dve');
}

/** An edit: the document before it, and the step maps that lead to the one after it. */
export interface EditFrom {
	doc: Node;
	maps: readonly StepMap[];
	/** It is an undo or a redo, which puts back the ids that were there. */
	undone?: boolean;
}

const hasId = (node: Node) => node.type.name === 'paragraph' || node.type.name === 'table';

interface Block {
	node: Node;
	pos: number;
	id: string;
}

/**
 * Which of `blocks`, those of the document after an edit, are the paragraphs and tables of the one
 * before: their ids, by position, each id once. A block is where it starts, unless all of its text
 * is in a later one (text put in at the start of a paragraph can end it there and leave the rest to
 * a new paragraph).
 */
function idsAfter({ doc: before, maps }: EditFrom, blocks: readonly Block[]): Map<number, string> {
	const mapping = new Mapping([...maps]);
	const starting = new Map(blocks.map((block) => [block.pos, block]));
	const ending = new Map(blocks.map((block) => [block.pos + block.node.nodeSize - 1, block]));
	const found = new Map<number, string>();
	const given = new Set<string>();
	before.descendants((node, pos) => {
		const id = hasId(node) && String(node.attrs.id || '');
		if (!id || given.has(id)) return;
		const start = mapping.mapResult(pos, 1);
		const end = mapping.mapResult(pos + node.nodeSize - 1, 1);
		const last = end.deletedAfter ? undefined : ending.get(end.pos);
		let now = start.deletedAfter ? undefined : starting.get(start.pos);
		if (last && (!now || (node.content.size && mapping.map(pos + 1, 1) > last.pos))) now = last;
		if (now?.node.type !== node.type) return;
		// Of joined paragraphs, the one whose id the text has now.
		const other = found.get(now.pos);
		if (other !== undefined && now.id !== id) return;
		if (other !== undefined) given.delete(other);
		found.set(now.pos, id);
		given.add(id);
	});
	return found;
}

/**
 * Repairs missing or duplicate block IDs on local transactions. Of blocks with one id, the one that
 * had it before the edit `from` keeps it, wherever a copy was put; without `from`, the first does.
 * With `from`, a paragraph that the edit took out and put in elsewhere has its own id there too, and
 * the id of one that ends a section is that of the paragraph with its end.
 */
export function repairCollaborativeDocumentIds(
	state: EditorState,
	clientId: string,
	idGenerator = createCollaborationIdGenerator(clientId),
	from?: EditFrom,
): Transaction | null {
	const blocks: Block[] = [];
	const reserved = new Set<string>();
	const ends =
		from && !from.undone
			? sectionEndsAfter(from.doc, state.doc, from.maps)
			: new Map<number, string>();
	let repeated = false;
	state.doc.descendants((node, pos) => {
		if (!hasId(node)) return;
		const id = String(node.attrs.id || '');
		blocks.push({ node, pos, id });
		if (!id || reserved.has(id) || (ends.get(pos) ?? id) !== id) repeated = true;
		reserved.add(id);
	});
	if (!repeated) return null;
	const kept = from ? idsAfter(from, blocks) : new Map<number, string>();
	const ending = new Set(ends.values());
	for (const [pos, id] of kept) if (ending.has(id)) kept.delete(pos);
	for (const [pos, id] of ends) kept.set(pos, id);
	const taken = new Set(kept.values());
	for (const id of taken) reserved.add(id);
	const gone: Node[] = [];
	from?.doc.descendants((node) => {
		if (hasId(node) && node.attrs.id && !reserved.has(String(node.attrs.id))) gone.push(node);
	});
	const moved: string[] = [];
	/** The id of the paragraph with this content that the edit took out. */
	const back = (node: Node): string | undefined => {
		const index = gone.findIndex(
			(each) => each.type === node.type && each.content.eq(node.content),
		);
		if (index < 0) return undefined;
		const id = String(gone.splice(index, 1)[0]!.attrs.id);
		moved.push(id);
		return id;
	};
	const { tr } = state;
	for (const { node, pos, id } of blocks) {
		let own = kept.get(pos);
		if (own === undefined && id && !taken.has(id)) {
			taken.add(id);
			continue;
		}
		if (own === id) continue;
		own ??= back(node);
		if (own === undefined) {
			const kind = node.type.name === 'table' ? 'table' : 'paragraph';
			do own = idGenerator(kind);
			while (reserved.has(own));
		}
		reserved.add(own);
		taken.add(own);
		tr.setNodeMarkup(pos, undefined, { ...node.attrs, id: own });
	}
	return tr.docChanged ? tr.setMeta(MOVED_BLOCKS_META, moved) : null;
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
 * What the earlier copies of a paragraph hold that a document has once: comments and the edges of
 * bookmarks. A later copy with them too would stretch the comment over all text between the two,
 * and write the bookmark twice.
 */
class HeldOnce {
	private readonly held = new Map<string, { comments: Set<string>; edges: Set<string> }>();

	/** The comments and anchors of the next copy of `id` that an earlier copy holds. */
	taken(id: string, comments: readonly string[], anchors: readonly TextAnchor[]) {
		const held = this.held.get(id) ?? { comments: new Set(), edges: new Set() };
		this.held.set(id, held);
		const key = ({ edge, name }: TextAnchor) => `${edge} ${name}`;
		const shared = new Set(comments.filter((comment) => held.comments.has(comment)));
		const own = anchors.filter((anchor) => !held.edges.has(key(anchor)));
		for (const comment of comments) held.comments.add(comment);
		for (const anchor of anchors) held.edges.add(key(anchor));
		return { shared, own };
	}
}

/** Marks the transaction of {@link separateDuplicateIds}, for {@link separatesDuplicates}. */
const SEPARATED_META = 'dve-separated-ids';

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
	const own = idsOfTheirOwn(ids);
	if (own.every((id) => id === undefined)) return null;
	const once = new HeldOnce();
	for (const [index, id] of own.entries()) {
		const node = state.doc.nodeAt(places[index]!)!;
		const at = transaction.mapping.map(places[index]!);
		if (id !== undefined) transaction.setNodeAttribute(at, 'id', id);
		if (node.type.name !== 'paragraph') continue;
		const comments = new Set<string>();
		node.descendants((child) => commentIdsFromNode(child).forEach((each) => comments.add(each)));
		const anchors = storedAnchors(node.attrs.bookmarkAnchors);
		const { shared, own: kept } = once.taken(ids[index]!, [...comments], anchors);
		if (id === undefined) continue;
		if (kept.length < anchors.length) {
			transaction.setNodeAttribute(at, 'bookmarkAnchors', kept.length ? kept : null);
			transaction.setNodeAttribute(at, 'bookmarks', anchorStartNames(kept));
		}
		if (shared.size) withoutCommentAnchors(transaction, shared, at, at + node.nodeSize);
	}
	if (!transaction.docChanged) return null;
	// Bookkeeping, not an edit: a locked control or a form does not refuse it, and it is no revision.
	return transaction
		.setMeta(CONTROL_EDIT_META, true)
		.setMeta(UNRECORDED_META, true)
		.setMeta(SEPARATED_META, true);
}

/**
 * Whether `tr` is what {@link separateDuplicateIds} does to `state` and nothing more. A protected
 * document takes it: everybody in the room must give the copies the same ids.
 */
export const separatesDuplicates = (tr: Transaction, state: EditorState): boolean =>
	tr.getMeta(SEPARATED_META) === true && separateDuplicateIds(state)?.doc.eq(tr.doc) === true;

/** `runs` without the comments `ids`, and without the points of only those. */
function withoutComments(runs: readonly TextRun[], ids: ReadonlySet<string>): TextRun[] {
	const left = runs.flatMap((run): TextRun[] => {
		if (!run.commentIds?.some((id) => ids.has(id))) return [run];
		const { commentIds, ...rest } = run;
		const others = commentIds.filter((id) => !ids.has(id));
		if (others.length) return [{ ...rest, commentIds: others }];
		return isCommentPoint(run) ? [] : [rest];
	});
	return left.length ? left : [{ text: '' }];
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
	const once = new HeldOnce();
	const separate = (paragraph: Paragraph): Paragraph => {
		const id = own[at++];
		const anchors = paragraph.bookmarkAnchors;
		const placed = anchors?.anchors ?? [];
		const starts = new Set(anchorStartNames(placed));
		const { shared, own: kept } = once.taken(
			paragraph.id,
			paragraph.runs.flatMap((run) => run.commentIds ?? []),
			// A name without an anchor is a bookmark around the paragraph.
			[
				...placed,
				...(paragraph.bookmarks ?? [])
					.filter((name) => !starts.has(name))
					.map((name): TextAnchor => ({ name, edge: 'start', offset: 0 })),
			],
		);
		if (id === undefined) return paragraph;
		const { bookmarks, bookmarkAnchors: _anchors, ...rest } = paragraph;
		const runs = shared.size ? withoutComments(paragraph.runs, shared) : paragraph.runs;
		const read = anchors?.basis;
		const basis = anchorsCurrent(paragraph.runs, anchors) ? anchorBasis(runs) : read;
		const names = new Set(anchorStartNames(kept));
		const left = bookmarks?.filter((name) => names.has(name));
		const anchorsLeft = placed.filter((anchor) => kept.includes(anchor));
		return {
			...rest,
			id,
			runs,
			...(left?.length && { bookmarks: left }),
			...(basis !== undefined &&
				anchorsLeft.length > 0 && {
					bookmarkAnchors: {
						basis,
						anchors: anchorsLeft,
					},
				}),
		};
	};
	return {
		...model,
		blocks: mapStoryBlocks(model.blocks, separate, (id) => own[at++] ?? id),
	};
}
