// Bookmarks in the body editor: each paragraph's `bookmarkAnchors` attribute holds the bookmark
// edges it contains at editor offsets, and `bookmarks` the names starting there. The plugin moves
// them through every edit as Word does (`anchorMappingPlugin`); the model adapter converts them to
// and from the model's character positions.
import type { Paragraph, TextRun } from 'ooxml-core/docx';
import {
	anchorMappingPlugin,
	anchorsCurrent,
	anchorsCurrentIn,
	anchorStartNames,
	markAnchorsCurrent,
	anchorsToEditor,
	anchorsToModel,
	paragraphAnchors,
	sortAnchors,
	trackChangesPluginKey,
	type ParagraphAnchors,
	type TextAnchor,
} from 'ooxml-core/docx/ui';
import type { Fragment, Node as ProseMirrorNode } from 'prosemirror-model';
import { PluginKey, type Plugin, type Transaction } from 'prosemirror-state';
import type { StepMap } from 'prosemirror-transform';

export const BOOKMARK_ANCHORS = 'bookmarkAnchors';
export const bookmarkAnchorsKey = new PluginKey('docx-bookmark-anchors');

/**
 * The editor anchors of a model paragraph whose editor content is `content`: its anchors, and a
 * range around the whole paragraph for each name in `bookmarks` that has none (code that names a
 * bookmark without placing it, such as a table of contents entry).
 */
export function editorBookmarkAnchors(
	paragraph: Paragraph,
	content: Fragment | readonly ProseMirrorNode[],
): TextAnchor[] | null {
	const anchors = anchorsToEditor(content, paragraph.bookmarkAnchors?.anchors ?? []);
	const size = Array.isArray(content)
		? (content as readonly ProseMirrorNode[]).reduce((sum, node) => sum + node.nodeSize, 0)
		: (content as Fragment).size;
	const placed = new Set(anchors.map((anchor) => anchor.name));
	for (const name of paragraph.bookmarks ?? [])
		if (!placed.has(name))
			anchors.push({ name, edge: 'start', offset: 0 }, { name, edge: 'end', offset: size });
	return anchors.length ? sortAnchors(anchors) : null;
}

/**
 * Builds a paragraph node from `paragraph` with its bookmark anchors, recording them as current
 * when they are the model's own (not a whole-paragraph range made up for a name without one).
 */
export function paragraphNodeWithBookmarks(
	paragraph: Paragraph,
	children: readonly ProseMirrorNode[],
	create: (bookmarkAnchors: TextAnchor[] | null) => ProseMirrorNode,
): ProseMirrorNode {
	const node = create(editorBookmarkAnchors(paragraph, children));
	const anchors = paragraph.bookmarkAnchors;
	const starts = new Set(
		(anchors?.anchors ?? []).filter((anchor) => anchor.edge === 'start').map((a) => a.name),
	);
	if (
		(!anchors || anchorsCurrent(paragraph.runs, anchors)) &&
		(paragraph.bookmarks ?? []).every((name) => starts.has(name))
	)
		markAnchorsCurrent(node, BOOKMARK_ANCHORS);
	return node;
}

/**
 * The model anchors of a paragraph node with these runs. Anchors the bookmark plugin did not keep
 * up to date (an editor without it) are those of `previous`, which the writer then moves by a
 * text diff.
 */
export function modelBookmarkAnchors(
	node: ProseMirrorNode,
	runs: readonly TextRun[],
	previous: Paragraph | undefined,
): ParagraphAnchors | undefined {
	if (!anchorsCurrentIn(node, BOOKMARK_ANCHORS)) return previous?.bookmarkAnchors;
	const anchors = node.attrs[BOOKMARK_ANCHORS] as TextAnchor[] | null;
	return anchors?.length
		? paragraphAnchors(runs, anchorsToModel(node.content, anchors))
		: undefined;
}

/** Whether a node's anchors are those of `previous` (their offsets compared in model units). */
export function sameBookmarkAnchors(
	previous: Paragraph,
	node: ProseMirrorNode,
	runs: readonly TextRun[],
): boolean {
	if (!anchorsCurrentIn(node, BOOKMARK_ANCHORS)) return true;
	const now = modelBookmarkAnchors(node, runs, previous)?.anchors ?? [];
	const before = previous.bookmarkAnchors?.anchors ?? [];
	return (
		now.length === before.length &&
		now.every((anchor, index) => {
			const other = before[index]!;
			return (
				anchor.name === other.name &&
				anchor.edge === other.edge &&
				anchor.offset === other.offset &&
				Boolean(anchor.block) === Boolean(other.block)
			);
		})
	);
}

/**
 * The step maps from the old document to the new one. Tracked changes undo an edit and make it
 * again as revisions (`trackChangesPlugin`): the text it seemed to delete is kept, so only the
 * tracked steps count.
 */
function netStepMaps(trs: readonly Transaction[]): StepMap[] {
	let tracked = -1;
	trs.forEach((tr, index) => {
		if ((tr.getMeta(trackChangesPluginKey) as { tracked?: boolean } | undefined)?.tracked)
			tracked = index;
	});
	if (tracked < 0) return trs.flatMap((tr) => tr.mapping.maps);
	const undone = trs
		.slice(0, tracked)
		.reduce((sum, tr) => sum + (tr.docChanged ? tr.steps.length : 0), 0);
	return [
		...trs[tracked]!.mapping.maps.slice(undone),
		...trs.slice(tracked + 1).flatMap((tr) => tr.mapping.maps),
	];
}

/** Keeps bookmarks with their text through every edit, undo and redo. */
export function bookmarkAnchorsPlugin(): Plugin {
	return anchorMappingPlugin({
		key: bookmarkAnchorsKey,
		attr: BOOKMARK_ANCHORS,
		cleared: { [BOOKMARK_ANCHORS]: null, bookmarks: [] },
		derive: (anchors) => ({ bookmarks: anchorStartNames(anchors) }),
		stepMaps: netStepMaps,
	});
}
