import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	anchorStartNames,
	anchorsByTextblock,
	collectAnchors,
	dispatchIsolatedCommand,
	mapAnchors,
	setsAnchors,
	storeAnchors,
	type PlacedAnchor,
} from 'ooxml-core/docx/ui';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { readableParagraph } from './model-adapter';

export const MAX_BOOKMARK_LENGTH = 40;

export type BookmarkNameProblem = 'empty' | 'start' | 'characters' | 'length';

/**
 * Word's bookmark naming rule: a letter first, then letters, digits and underscores, at most 40
 * characters, no spaces. Returns the first rule the name breaks, or null when it is valid. Names
 * starting with `_` are Word's hidden bookmarks, which only Word itself creates.
 */
export function bookmarkNameProblem(name: string): BookmarkNameProblem | null {
	if (!name) return 'empty';
	if (!/^\p{L}/u.test(name)) return 'start';
	if (!/^[\p{L}\p{N}_]+$/u.test(name)) return 'characters';
	if ([...name].length > MAX_BOOKMARK_LENGTH) return 'length';
	return null;
}

/** A bookmark of a story and the range of its document it covers. */
export interface BookmarkRange {
	name: string;
	from: number;
	to: number;
}

export const isHiddenBookmark = (name: string) => name.startsWith('_');
/** Bookmark names are compared without regard to case, as in Word. */
export const sameBookmarkName = (a: string, b: string) =>
	a.toLocaleLowerCase() === b.toLocaleLowerCase();

/**
 * Every bookmark edge of `doc`. A name a paragraph lists without anchors (an older document
 * state) covers that whole paragraph.
 */
function allAnchors(doc: ProseMirrorNode): PlacedAnchor[] {
	const anchors = collectAnchors(doc, BOOKMARK_ANCHORS);
	const named = new Set(anchors.map((anchor) => anchor.name));
	doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		for (const name of (readableParagraph(node.attrs).bookmarks as string[] | undefined) ?? [])
			if (!named.has(name)) {
				named.add(name);
				anchors.push(
					{ name, edge: 'start', offset: 0, pos: pos + 1 },
					{ name, edge: 'end', offset: node.content.size, pos: pos + 1 + node.content.size },
				);
			}
		return false;
	});
	return anchors;
}

/**
 * The bookmarks of `doc` in document order (by where they start), each from its start to its end.
 * A bookmark whose end is outside `doc` ends with the paragraph it starts in.
 */
export function bookmarkRanges(doc: ProseMirrorNode): BookmarkRange[] {
	const anchors = allAnchors(doc);
	const ends = new Map<string, number>();
	for (const anchor of anchors) if (anchor.edge === 'end') ends.set(anchor.name, anchor.pos);
	const ranges: BookmarkRange[] = [];
	for (const anchor of anchors) {
		if (anchor.edge !== 'start') continue;
		const end = ends.get(anchor.name) ?? doc.resolve(anchor.pos).end();
		ranges.push({ name: anchor.name, from: anchor.pos, to: Math.max(anchor.pos, end) });
	}
	return ranges.sort((a, b) => a.from - b.from || a.to - b.to);
}

/** Stores `anchors` as the bookmarks of `tr.doc`. */
function store(tr: Transaction, anchors: readonly PlacedAnchor[]): Transaction {
	return storeAnchors(tr, BOOKMARK_ANCHORS, anchorsByTextblock(tr.doc, anchors), (list) => ({
		bookmarks: anchorStartNames(list),
	}));
}

/**
 * The bookmark edges of `tr.doc`. The bookmark plugin does not move the bookmarks of a
 * transaction that sets them, so those its earlier steps moved are moved here.
 */
function currentAnchors(tr: Transaction): PlacedAnchor[] {
	return !tr.docChanged || setsAnchors(tr, BOOKMARK_ANCHORS)
		? allAnchors(tr.doc)
		: mapAnchors(allAnchors(tr.before), tr.mapping.maps);
}

/**
 * Adds the bookmark `name` around `from`..`to` of `tr.doc` (a position for an empty one),
 * replacing a bookmark of the same name compared without regard to case, as Word does.
 */
export function setBookmark(tr: Transaction, name: string, from: number, to = from): Transaction {
	const kept = currentAnchors(tr).filter((anchor) => !sameBookmarkName(anchor.name, name));
	return store(tr, [
		...kept,
		{ name, edge: 'start', offset: 0, pos: Math.min(from, to) },
		{ name, edge: 'end', offset: 0, pos: Math.max(from, to) },
	]);
}

/**
 * Keeps the bookmarks of the textblock at `pos` around their text in `tr`, whose steps replaced
 * text by the same text in another form (a phonetic guide over it), which is no deletion.
 */
export function keepBookmarks(tr: Transaction, pos: number): Transaction {
	const at = tr.before.resolve(pos).before();
	const node = tr.doc.nodeAt(at);
	const before = allAnchors(tr.before);
	const inside = (place: number) => place > at && place < at + tr.before.nodeAt(at)!.nodeSize;
	if (!node || !before.some((anchor) => inside(anchor.pos))) return tr;
	const starts = new Map(
		before.flatMap(({ name, edge, pos: place }) => (edge === 'start' ? [[name, place]] : [])),
	);
	const anchors = before.map((anchor) => ({
		...anchor,
		// An empty bookmark inside replaced text stays empty.
		pos: tr.mapping.map(
			anchor.pos,
			anchor.edge === 'start' || starts.get(anchor.name) === anchor.pos ? -1 : 1,
		),
	}));
	const list = anchorsByTextblock(tr.doc, anchors).get(at) ?? [];
	// Set even where the offsets are the same: the bookmark plugin then leaves them alone.
	return tr
		.setNodeAttribute(at, BOOKMARK_ANCHORS, list.length ? list : null)
		.setNodeAttribute(at, 'bookmarks', anchorStartNames(list));
}

/** Takes the bookmark `name`, compared without regard to case, out of `tr.doc`. */
export function removeBookmark(tr: Transaction, name: string): Transaction {
	return store(
		tr,
		currentAnchors(tr).filter((anchor) => !sameBookmarkName(anchor.name, name)),
	);
}

export type BookmarkOrder = 'name' | 'location';
/** What adding a bookmark did, or why it did nothing. */
export type BookmarkAdded = 'added' | 'moved' | BookmarkNameProblem | 'unavailable';

/** Bookmark names, by name or in document order; Word's hidden `_` ones only with `hidden`. */
export function listBookmarks(
	view: EditorView,
	{ order = 'location', hidden = false }: { order?: BookmarkOrder; hidden?: boolean } = {},
): string[] {
	const names = bookmarkRanges(view.state.doc)
		.map((range) => range.name)
		.filter((name) => hidden || !isHiddenBookmark(name));
	return order === 'name' ? names.sort((a, b) => a.localeCompare(b)) : names;
}

/**
 * Word's Bookmark > Add: bookmarks the selection (an empty bookmark at the caret). A bookmark of
 * the same name (compared without regard to case) moves here, as in Word. Returns `added`,
 * `moved`, or the naming problem. `also` adds to the transaction, before it is dispatched.
 */
export function addBookmark(
	view: EditorView,
	name: string,
	also?: (tr: Transaction) => void,
): BookmarkAdded {
	if (!view.editable) return 'unavailable';
	const problem = bookmarkNameProblem(name);
	if (problem) return problem;
	const { from, to, $from } = view.state.selection;
	if (!$from.parent.isTextblock && !view.state.doc.resolve(to).parent.isTextblock)
		return 'unavailable';
	const existing = bookmarkRanges(view.state.doc).some((range) =>
		sameBookmarkName(range.name, name),
	);
	const tr = setBookmark(view.state.tr, name, from, to);
	also?.(tr);
	dispatchIsolatedCommand(view.state, (next) => view.dispatch(next), tr);
	return existing ? 'moved' : 'added';
}

/** Bookmark > Delete: removes the named bookmark, leaving its text. Returns whether it existed. */
export function deleteBookmark(view: EditorView, name: string): boolean {
	if (!view.editable) return false;
	const anchors = allAnchors(view.state.doc);
	if (!anchors.some((anchor) => anchor.name === name)) return false;
	const kept = anchors.filter((anchor) => anchor.name !== name);
	dispatchIsolatedCommand(view.state, (tr) => view.dispatch(tr), store(view.state.tr, kept));
	return true;
}

/** Bookmark > Go To (and Go To on the Find menu): selects the bookmark and scrolls to it. */
export function goToBookmark(view: EditorView, name: string): boolean {
	const range = bookmarkRanges(view.state.doc).find((item) => item.name === name);
	if (!range) return false;
	const { doc } = view.state;
	const selection =
		range.from === range.to
			? TextSelection.near(doc.resolve(range.from))
			: TextSelection.between(doc.resolve(range.from), doc.resolve(range.to));
	view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
	view.focus();
	return true;
}
