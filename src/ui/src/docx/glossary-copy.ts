// What a copy of a building block must know of the document it goes into, and the check of what it
// brings: an entry is content of a file, so its fields are held to the same rule as a paste.
import {
	copyGlossaryBlocks,
	createDocument,
	modelBookmarkNames,
	type Block,
	type DocumentModel,
	type GlossaryCopyOptions,
	type GlossaryEntry,
} from 'ooxml-core/docx';
import {
	anchorsCurrentIn,
	markAnchorsCurrent,
	pastedFieldSlice,
	storedAnchors,
} from 'ooxml-core/docx/ui';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { knownLists } from './known-lists';
import { docToModel, modelToDoc, readableParagraph } from './model-adapter';

/** How many of the first `at` positions of `was` hold field markers that `now` lacks, for each `at`. */
function removedMarkers(was: Node, now: Node): Uint32Array {
	const removed = new Uint32Array(was.content.size + 1);
	let kept = 0;
	was.forEach((node, offset) => {
		const gone =
			node.type.name === 'fieldMarker' &&
			(kept >= now.content.size || !now.nodeAt(kept)!.hasMarkup(node.type, node.attrs, node.marks));
		const before = removed[offset]!;
		for (let at = 1; at <= node.nodeSize; at++) removed[offset + at] = before + (gone ? at : 0);
		if (!gone) kept += node.nodeSize;
	});
	return removed;
}

/** `now`, which is `was` without some field markers, with the bookmarks of `was` where they stood. */
function withBookmarksOf(was: Node, now: Node): Node {
	// Inline content is one node shorter for each marker removed before it.
	if (was.isLeaf || was.type !== now.type) return now;
	if (!was.isTextblock) {
		const children: Node[] = [];
		now.forEach((child, _offset, index) => children.push(withBookmarksOf(was.child(index), child)));
		return now.copy(Fragment.fromArray(children));
	}
	const anchors = storedAnchors(was.attrs[BOOKMARK_ANCHORS]);
	let node = now;
	if (anchors.length) {
		const removed = removedMarkers(was, now);
		const moved = anchors.map((anchor) => ({
			...anchor,
			offset: anchor.offset - (removed[Math.min(anchor.offset, was.content.size)] ?? 0),
		}));
		node = now.type.create({ ...now.attrs, [BOOKMARK_ANCHORS]: moved }, now.content, now.marks);
	}
	if (anchorsCurrentIn(was, BOOKMARK_ANCHORS)) markAnchorsCurrent(node, BOOKMARK_ANCHORS);
	return node;
}

/**
 * `content` without the fields that reach outside the document: their result stays as text, and
 * `onReduced` is told.
 */
export function withoutOutsideFields(content: Fragment, onReduced: () => void): Fragment {
	const kept = pastedFieldSlice(new Slice(content, 0, 0)).content;
	if (kept.eq(content)) return content;
	onReduced();
	const nodes: Node[] = [];
	kept.forEach((node, _offset, index) => nodes.push(withBookmarksOf(content.child(index), node)));
	return Fragment.fromArray(nodes);
}

/** {@link withoutOutsideFields} for a note or a text box, which is not in the editor's document. */
function checkStory(blocks: Block[], onReduced: () => void): Block[] {
	const model = { ...createDocument(), blocks };
	const doc = modelToDoc(model);
	const content = withoutOutsideFields(doc.content, onReduced);
	return content === doc.content ? blocks : docToModel(doc.copy(content), model).blocks;
}

/**
 * The options for a copy that goes into `view`; `asText` when only the text of a paragraph does.
 * `onReduced` is told of a field in a note or text box that leaves only its result.
 */
export function entryCopyOptions(
	view: EditorView,
	model: DocumentModel,
	asText: boolean,
	onReduced: () => void,
): GlossaryCopyOptions {
	const usedBookmarks = modelBookmarkNames(model);
	const add = (name: string) => usedBookmarks.add(name.toLowerCase());
	// The view can be ahead of the model.
	view.state.doc.descendants((node) => {
		if (node.type.name !== 'paragraph') return true;
		(readableParagraph(node.attrs).bookmarks as string[] | null)?.forEach(add);
		for (const { name } of storedAnchors(node.attrs[BOOKMARK_ANCHORS])) add(name);
		return false;
	});
	return { usedBookmarks, asText, checkStory: (blocks) => checkStory(blocks, onReduced) };
}

/** A copy of the entry as listed, for `doc`, without what its part of a file keeps beside it. */
export function copyListedEntry(
	entry: GlossaryEntry,
	prefix: string,
	model: DocumentModel,
	doc: Node,
	options: GlossaryCopyOptions,
): { blocks: Block[]; partial: boolean } {
	// An entry made in this document since it was opened names this document's lists. Some of them it
	// can have left behind, by joining a room.
	const isOwn = !entry.loaded && model.glossary?.includes(entry) === true;
	const keepLists = isOwn && knownLists(model, doc);
	const { blocks, partial } = copyGlossaryBlocks(entry.blocks, prefix, { ...options, keepLists });
	return { blocks, partial: partial || entry.partial === true };
}
